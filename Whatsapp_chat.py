import json
import random
import sys
import time
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import List, Optional, Union

import pandas as pd
from playwright.sync_api import (
    BrowserContext,
    Page,
    TimeoutError as PlaywrightTimeoutError,
    sync_playwright,
)

# --------------------------------------------------------------------------
# Config
# --------------------------------------------------------------------------

SCRIPT_DIR = Path(__file__).resolve().parent
CONTACTS_FILE = SCRIPT_DIR / "contacts.xlsx"
SESSION_DIR = SCRIPT_DIR / "wa_session"       # persistent Chromium profile
SCREENSHOT_DIR = SCRIPT_DIR / "screenshots"
TODAY = datetime.now().strftime("%Y-%m-%d")
JSON_REPORT = SCRIPT_DIR / f"whatsapp_report_{TODAY}.json"
XLSX_REPORT = SCRIPT_DIR / f"whatsapp_report_{TODAY}.xlsx"

WHATSAPP_URL = "https://web.whatsapp.com"
NAV_TIMEOUT = 60_000     # ms - generous for slow first loads
ACTION_TIMEOUT = 20_000  # ms - for ordinary element waits
SEARCH_RESULTS_TIMEOUT = 12_000  # ms - bumped up from 8000, WA search can be slow


def wait_for_any_selector(page: Page, selectors: List[str], timeout: int = ACTION_TIMEOUT) -> Optional[str]:
    """Return the first selector (from a list of fallbacks) that appears on the page."""
    combined = ", ".join(selectors)
    try:
        page.wait_for_selector(combined, timeout=timeout)
    except PlaywrightTimeoutError:
        return None
    for selector in selectors:
        if page.locator(selector).count() > 0:
            return selector
    return None


def human_delay(lo: float = 2.0, hi: float = 5.0) -> None:
    """Random delay between actions, to look less bot-like and avoid bans."""
    time.sleep(random.uniform(lo, hi))


def debug_screenshot(page: Page, label: str) -> str:
    """Save a full-page screenshot for debugging failed steps. Never raises."""
    try:
        SCREENSHOT_DIR.mkdir(parents=True, exist_ok=True)
        safe_label = "".join(ch if ch.isalnum() or ch in "+_-" else "_" for ch in label)
        path = SCREENSHOT_DIR / f"debug_{safe_label}_{datetime.now().strftime('%H%M%S')}.png"
        page.screenshot(path=str(path))
        print(f"  [debug] screenshot saved: {path}")
        return str(path)
    except Exception as e:
        print(f"  [debug] could not save debug screenshot: {e}")
        return ""


# --------------------------------------------------------------------------
# Report data model
# --------------------------------------------------------------------------

@dataclass
class ContactResult:
    name: str
    phone: str
    message_sent: str = ""
    status: str = "pending"  # sent / failed / not_found
    error: Optional[str] = None
    screenshot_path: Optional[str] = None
    last_messages: list = field(default_factory=list)
    timestamp: str = ""

    def to_dict(self):
        return {
            "name": self.name,
            "phone": self.phone,
            "message_sent": self.message_sent,
            "status": self.status,
            "error": self.error,
            "screenshot_path": self.screenshot_path,
            "last_messages": self.last_messages,
            "timestamp": self.timestamp,
        }


# --------------------------------------------------------------------------
# WhatsApp Web helpers
# --------------------------------------------------------------------------

def login(page: Page) -> None:
    """Open WhatsApp Web and wait until the chat list (or QR code) is ready."""
    page.goto(WHATSAPP_URL, timeout=NAV_TIMEOUT)
    page.wait_for_load_state("domcontentloaded", timeout=NAV_TIMEOUT)

    qr_selectors = [
        "canvas[aria-label='Scan this QR code to link a device']",
        "div[aria-label='Scan this QR code to link a device']",
    ]
    chat_selectors = [
        "div[aria-label='Chat list']",
        "div[data-testid='conversation-list']",
        "div[data-testid='left-pane']",
    ]

    login_ready = wait_for_any_selector(page, qr_selectors + chat_selectors, timeout=NAV_TIMEOUT)
    if login_ready is None:
        raise RuntimeError("WhatsApp Web did not load in time. Check your internet connection.")

    if wait_for_any_selector(page, qr_selectors, timeout=5_000) is not None:
        print("Scan the QR code shown in the browser window with your phone...")
        print("(WhatsApp app > Linked Devices > Link a Device)")
        chat_selector = wait_for_any_selector(page, chat_selectors, timeout=120_000)
        if chat_selector is None:
            raise RuntimeError("WhatsApp QR flow timed out before login completed.")
        print("Logged in successfully.")
    else:
        print("Already logged in (existing session).")

    page.wait_for_timeout(2000)  # let the chat list finish hydrating


def dump_candidate_elements(page: Page, css: str, label: str, limit: int = 10) -> None:
    """
    Print the attributes of up to `limit` elements matching a broad CSS
    selector, so a stale specific selector can be replaced with the real
    current one instead of guessed at. Never raises.
    """
    try:
        handles = page.locator(css).all()[:limit]
        if not handles:
            print(f"  [debug] {label}: no elements matched '{css}' either")
            return
        print(f"  [debug] {label}: {len(handles)} candidate element(s) found for '{css}':")
        for i, el in enumerate(handles):
            try:
                attrs = el.evaluate(
                    "e => ({tag: e.tagName, role: e.getAttribute('role'), "
                    "ariaLabel: e.getAttribute('aria-label'), "
                    "dataTab: e.getAttribute('data-tab'), "
                    "dataTestId: e.getAttribute('data-testid'), "
                    "dataIcon: e.getAttribute('data-icon'), "
                    "contentEditable: e.getAttribute('contenteditable'), "
                    "title: e.getAttribute('title')})"
                )
                print(f"    [{i}] {attrs}")
            except Exception as inner_e:
                print(f"    [{i}] could not read attributes: {inner_e}")
    except Exception as e:
        print(f"  [debug] could not query '{css}': {e}")


def find_result_row_by_text(page: Page, text: str):
    """
    Find a clickable search-result row whose visible text contains `text`,
    without depending on a specific role/aria-label/class -- those change
    with WhatsApp Web updates, but the visible text and the fact that a
    row is focusable/clickable are much more stable.

    Returns a Locator for the first matching clickable ancestor, or None.
    The "Chats" section renders first in the DOM (above "Contacts" and
    "Groups in common"), so the first valid match top-to-bottom is
    normally the real chat entry rather than a "X is also in this group"
    mention.
    """
    candidates = page.get_by_text(text, exact=False)
    count = candidates.count()
    if count == 0:
        return None
    for i in range(count):
        el = candidates.nth(i)
        row = el.locator(
            "xpath=ancestor-or-self::*["
            "@tabindex='0' or @role='button' or @role='listitem' or @role='row'"
            "][1]"
        )
        if row.count() > 0:
            return row.first
    return None


def dump_last_outgoing_bubble_icons(page: Page) -> None:
    """
    Print every data-icon / data-testid-bearing element near the LAST
    outgoing message's tail icon. We anchor on 'tail-out' (confirmed
    earlier to mark outgoing message bubbles) rather than a CSS class
    like 'message-out', since that class no longer exists in the current
    WhatsApp Web markup. Never raises.
    """
    try:
        js = """
        () => {
            const tails = Array.from(document.querySelectorAll(
                "span[data-testid='tail-out'], span[data-icon='tail-out']"
            ));
            if (tails.length === 0) return null;
            let container = tails[tails.length - 1];
            // Walk up a handful of ancestor levels to capture the whole
            // message row (timestamp + status ticks live near the tail,
            // not inside the same span).
            for (let i = 0; i < 6 && container.parentElement; i++) {
                container = container.parentElement;
            }
            const icons = Array.from(container.querySelectorAll(
                "span[data-icon], span[data-testid], svg"
            ));
            return icons.map(e => {
                const titleEl = e.querySelector ? e.querySelector('title') : null;
                return {
                    tag: e.tagName,
                    ariaLabel: e.getAttribute('aria-label'),
                    dataIcon: e.getAttribute('data-icon'),
                    dataTestId: e.getAttribute('data-testid'),
                    svgTitle: titleEl ? titleEl.textContent : null,
                    outerHtmlSnippet: e.outerHTML ? e.outerHTML.slice(0, 300) : null,
                };
            });
        }
        """
        result = page.evaluate(js)
        if result is None:
            print("  [debug] no 'tail-out' (outgoing message) icon found on page at all")
            return
        print(f"  [debug] {len(result)} icon-ish element(s) found near the last outgoing message tail:")
        for i, attrs in enumerate(result):
            print(f"    [{i}] {attrs}")
    except Exception as e:
        print(f"  [debug] could not inspect last outgoing message tail: {e}")



def search_contact(page: Page, query: str) -> bool:
    """
    Search for a contact/number and open the first matching chat.
    Returns True if a chat was opened, False if nothing matched.
    """
    search_box_selectors = [
        "input[aria-label='Search or start a new chat']",  # current WA Web (2026) -- real <input>, not contenteditable
        "input[data-tab='3']",
        "div[contenteditable='true'][data-tab='3']",
        "div[contenteditable='true'][data-testid='chat-list-search']",
        "div[contenteditable='true'][aria-label='Search input']",
    ]
    search_box_selector = wait_for_any_selector(page, search_box_selectors, timeout=ACTION_TIMEOUT)
    if search_box_selector is None:
        print(f"  [debug] search box itself never appeared for query {query!r}")
        debug_screenshot(page, f"nosearchbox_{query}")
        dump_candidate_elements(page, "div[contenteditable='true']", "contenteditable divs")
        dump_candidate_elements(page, "[role='textbox']", "role=textbox elements")
        return False

    search_box = page.locator(search_box_selector)
    search_box.click()
    search_box.fill("")  # clear any previous query
    page.keyboard.type(query, delay=50)
    page.wait_for_timeout(2000)  # let results render

    row = find_result_row_by_text(page, query)
    if row is None:
        debug_screenshot(page, f"noresults_{query}")
        dump_candidate_elements(page, "[tabindex='0']", "tabindex=0 elements")
        dump_candidate_elements(page, "[role='row']", "role=row elements")
        dump_candidate_elements(page, "[role='listitem']", "role=listitem elements")
        try:
            search_box.press("Escape")
        except Exception:
            pass
        return False

    try:
        row_text = row.inner_text().replace("\n", " | ")
        print(f"  [debug] clicking result row with text: {row_text[:120]!r}")
    except Exception:
        pass

    row.click()
    page.wait_for_timeout(1000)
    debug_screenshot(page, f"afterclick_{query}")

    # Confirm a chat actually opened by waiting for the message box.
    message_box_selectors = [
        "div[contenteditable='true'][data-tab='10']",
        "div[contenteditable='true'][data-testid='conversation-composer']",
        "div[contenteditable='true'][data-testid='conversation-compose-box']",
        "div[aria-label='Type a message']",
        "footer div[contenteditable='true']",
        "div[role='textbox'][contenteditable='true']",
    ]
    msg_box_selector = wait_for_any_selector(page, message_box_selectors, timeout=ACTION_TIMEOUT)
    if msg_box_selector is None:
        debug_screenshot(page, f"nomsgbox_{query}")
        dump_candidate_elements(page, "div[contenteditable='true']", "contenteditable divs (post-click)")
        dump_candidate_elements(page, "footer [role='textbox']", "textbox elements inside footer")
        dump_candidate_elements(page, "[role='textbox']", "any role=textbox elements")
    return msg_box_selector is not None


def send_message(page: Page, text: str) -> None:
    """Type into the message box and send, waiting for a new outgoing bubble."""
    message_box_selectors = [
        "div[contenteditable='true'][data-tab='10']",
        "div[contenteditable='true'][data-testid='conversation-composer']",
        "div[contenteditable='true'][data-testid='conversation-compose-box']",
        "div[role='textbox'][contenteditable='true']",
        "footer div[contenteditable='true']",
        "div[aria-label='Type a message']",
    ]
    message_box_selector = wait_for_any_selector(page, message_box_selectors, timeout=ACTION_TIMEOUT)
    if message_box_selector is None:
        raise RuntimeError("Message box was not available in the active chat.")

    box = page.locator(message_box_selector)
    box.click()

    before_copyable = page.locator("div.copyable-text").count()
    before_tail = page.locator("span[data-testid='tail-out'], span[data-icon='tail-out']").count()

    # Type line by line so any newlines in the template become Shift+Enter.
    for i, line in enumerate(text.split("\n")):
        if i > 0:
            page.keyboard.press("Shift+Enter")
        page.keyboard.type(line, delay=20)

    page.wait_for_timeout(500)
    page.keyboard.press("Enter")

    deadline = time.time() + (ACTION_TIMEOUT / 1000)
    sent = False
    while time.time() < deadline:
        if page.locator("span[data-testid='tail-out'], span[data-icon='tail-out']").count() > before_tail:
            sent = True
            break
        if page.locator("div.copyable-text").count() > before_copyable:
            sent = True
            break
        time.sleep(0.25)

    if not sent:
        check_selectors = [
            "span[data-icon^='msg-check']",
            "span[data-icon^='msg-dblcheck']",
            "span[data-icon^='status-']",
            "span[aria-label='Sent']",
            "span[aria-label='Delivered']",
            "span[aria-label='Read']",
        ]
        sent_tick = wait_for_any_selector(page, check_selectors, timeout=5_000)
        if sent_tick is None:
            print("[info] message submit completed, but the current WhatsApp status icon is not visible yet.")
            return


def screenshot_last_message(page: Page, out_path: Path) -> str:
    """Screenshot the last outgoing message bubble; falls back to full page."""
    out_path.parent.mkdir(parents=True, exist_ok=True)
    try:
        bubbles = page.locator("div.message-out")
        if bubbles.count() > 0:
            bubbles.last.screenshot(path=str(out_path))
        else:
            page.screenshot(path=str(out_path))
    except Exception:
        page.screenshot(path=str(out_path))
    return str(out_path)


def extract_last_messages(page: Page, count: int = 3) -> list:
    """Grab the last `count` messages (in or out) from the open chat."""
    messages: List[dict] = []
    try:
        bubbles = page.locator("div.copyable-text")  # wraps each in/out message
        total = bubbles.count()
        if total == 0:
            return messages

        start = max(0, total - count)
        for i in range(start, total):
            bubble = bubbles.nth(i)
            try:
                meta = bubble.get_attribute("data-pre-plain-text") or ""
                text_el = bubble.locator("span.selectable-text")
                text = text_el.first.inner_text() if text_el.count() > 0 else ""
                messages.append({"meta": meta.strip(), "text": text.strip()})
            except Exception:
                continue
    except Exception:
        pass
    return messages


# --------------------------------------------------------------------------
# Contacts + reports
# --------------------------------------------------------------------------

def normalize_phone(raw: str, default_country_code: str = "91") -> str:
    """
    Clean up a phone number regardless of how Excel mangled it:
      - strips spaces, dashes, parentheses, stray quote marks
      - drops a trailing '.0' left over from Excel treating it as a number
      - adds '+' back if it's missing
      - if there's no country code at all (bare 10-digit number), prepends
        default_country_code (change this if most of your contacts aren't
        Indian numbers)
    """
    s = str(raw).strip()
    s = s.replace("'", "").replace('"', "")
    for ch in (" ", "-", "(", ")"):
        s = s.replace(ch, "")
    if s.endswith(".0"):  # Excel sometimes stores phone numbers as floats
        s = s[:-2]

    if not s:
        return s

    if s.startswith("+"):
        return s

    digits = "".join(ch for ch in s if ch.isdigit())
    if len(digits) == 10:  # bare local number, no country code at all
        return f"+{default_country_code}{digits}"
    return f"+{digits}"  # has extra digits already (likely a country code) -- just add '+'


def load_contacts(path: Union[str, Path]) -> pd.DataFrame:
    p = Path(path).expanduser()
    if not p.is_absolute():
        p = (SCRIPT_DIR / p).resolve()
    if not p.exists():
        raise FileNotFoundError(
            f"'{p}' not found. Create an Excel file with columns: "
            "Name, Phone, Message (Message is optional)."
        )

    # dtype=str forces pandas to read every cell as text, so it can never
    # silently reinterpret "+919786462302" as a number and drop the '+'.
    df = pd.read_excel(p, dtype=str)
    df.columns = [str(col).strip() for col in df.columns]

    required = {"Name", "Phone"}
    if not required.issubset(df.columns):
        raise ValueError(f"contacts.xlsx must have at least columns: {required}")

    if "Message" not in df.columns:
        df["Message"] = ""

    df["Name"] = df["Name"].fillna("").astype(str).str.strip()
    df["Phone"] = df["Phone"].fillna("").astype(str).apply(normalize_phone)
    df["Message"] = df["Message"].fillna("").astype(str)

    print("Loaded contacts:")
    for _, r in df.iterrows():
        print(f"  {r['Name']!r} -> {r['Phone']!r}")

    return df


def save_reports(results: List[ContactResult]) -> None:
    # Full JSON report
    payload = {
        "run_date": TODAY,
        "total_contacts": len(results),
        "sent": sum(1 for r in results if r.status == "sent"),
        "failed": sum(1 for r in results if r.status == "failed"),
        "not_found": sum(1 for r in results if r.status == "not_found"),
        "results": [r.to_dict() for r in results],
    }
    with open(JSON_REPORT, "w", encoding="utf-8") as f:
        json.dump(payload, f, indent=2, ensure_ascii=False)
    print(f"\nSaved {JSON_REPORT.name}")

    # Summary Excel report
    summary_rows = [
        {
            "Name": r.name,
            "Phone": r.phone,
            "Status": r.status,
            "Message Sent": r.message_sent,
            "Screenshot": r.screenshot_path or "",
            "Last Messages Extracted": len(r.last_messages),
            "Error": r.error or "",
            "Timestamp": r.timestamp,
        }
        for r in results
    ]

    xlsx_path = XLSX_REPORT
    try:
        pd.DataFrame(summary_rows).to_excel(xlsx_path, index=False)
    except PermissionError:
        # The target file is locked -- almost always because it's open in
        # Excel right now, or a previous run's file/OneDrive sync still has
        # a handle on it. Fall back to a timestamped filename instead of
        # crashing and losing the summary.
        fallback = xlsx_path.with_name(
            f"{xlsx_path.stem}_{datetime.now().strftime('%H%M%S')}{xlsx_path.suffix}"
        )
        print(
            f"'{xlsx_path.name}' is locked (probably open in Excel) -- "
            f"saving as '{fallback.name}' instead. Close the file in Excel "
            f"before the next run to avoid this."
        )
        pd.DataFrame(summary_rows).to_excel(fallback, index=False)
        xlsx_path = fallback

    print(f"Saved {xlsx_path.name}")


# --------------------------------------------------------------------------
# Main run
# --------------------------------------------------------------------------

def run() -> None:
    contacts_df = load_contacts(CONTACTS_FILE)
    results: List[ContactResult] = []

    with sync_playwright() as p:
        context: BrowserContext = p.chromium.launch_persistent_context(
            SESSION_DIR,
            headless=False,  # WhatsApp Web needs a visible/QR-scannable window
            viewport={"width": 1280, "height": 900},
        )
        page = context.new_page()
        page.set_default_timeout(ACTION_TIMEOUT)

        try:
            login(page)
        except Exception as e:
            print(f"Login failed: {e}")
            context.close()
            sys.exit(1)

        for _, row in contacts_df.iterrows():
            name = str(row["Name"]).strip()
            phone = str(row["Phone"]).strip()
            template = str(row["Message"]).strip() or "Hi {name}, this is an automated test message."
            message = template.replace("{name}", name)

            result = ContactResult(
                name=name,
                phone=phone,
                message_sent=message,
                timestamp=datetime.now().isoformat(timespec="seconds"),
            )

            print(f"\n--- Processing {name} ({phone}) ---")
            try:
                # Prefer searching by phone number (unambiguous), fall back to name.
                found = search_contact(page, phone)
                if not found:
                    found = search_contact(page, name)

                if not found:
                    result.status = "not_found"
                    result.error = "Contact not found in WhatsApp search"
                    print(f"  Contact not found: {name} / {phone}")
                    results.append(result)
                    human_delay()
                    continue

                human_delay(1, 2)
                send_message(page, message)
                print(f"  Message sent to {name}")

                shot_path = SCREENSHOT_DIR / f"{name.replace(' ', '_')}_{TODAY}.png"
                result.screenshot_path = screenshot_last_message(page, shot_path)

                human_delay(1, 2)
                result.last_messages = extract_last_messages(page, count=3)

                result.status = "sent"

            except PlaywrightTimeoutError as e:
                result.status = "failed"
                result.error = f"Timeout: {e}"
                print(f"  Timeout while handling {name}: {e}")
            except Exception as e:
                result.status = "failed"
                result.error = str(e)
                print(f"  Error while handling {name}: {e}")

            results.append(result)
            human_delay()  # 2-5s cooldown before the next contact

        context.close()

    save_reports(results)


if __name__ == "__main__":
    run()