"""
playwright_assign.py
WhatsApp Message Sender + Smart Data Extractor using Playwright (Python).

Reads contacts.xlsx (Name, Phone, Message), searches each contact on WhatsApp
Web, sends a personalised message, screenshots the result, extracts the last 3
messages from the thread, and writes a dated JSON + Excel report.
"""

import json
import os
import random
import re
import time
from datetime import date
from urllib.parse import quote

import pandas as pd
from playwright.sync_api import sync_playwright

# ----------------------------------------------------------------------------
# Config
# ----------------------------------------------------------------------------

CONTACTS_CANDIDATES = ("contacts.xlsx", "Contacts.xlsx")
SESSION_DIR = os.path.abspath("wa_session")   # absolute: a relative user-data-dir
SHOT_DIR = "screenshots"                      # can land outside the project
DIAG_DIR = "diagnostics"

today = date.today().isoformat()
os.makedirs(SHOT_DIR, exist_ok=True)
os.makedirs(DIAG_DIR, exist_ok=True)

# Selectors. WhatsApp obfuscates its CSS classes and renames them without
# notice, so every element gets a fallback chain built on stable attributes
# (role=, data-id, data-icon) rather than class names.
COMPOSER = (
    "#main footer div[contenteditable='true'][data-tab='10'], "
    "#main footer div[contenteditable='true'], "
    "footer div[contenteditable='true']"
)
SEARCH_BOX = (
    "#side div[contenteditable='true'][data-tab='3'], "
    "div[contenteditable='true'][data-tab='3'], "
    "#side div[contenteditable='true']"
)
SEND_BTN = (
    "#main footer [data-icon='send'], "
    "#main footer [data-icon='wds-ic-send-filled'], "
    "#main footer button[aria-label*='end'], "
    "#main footer [role='button'][aria-label*='end']"
)
RESULT_ROW = "#pane-side [role='listitem'], #pane-side [role='row']"
MSG_LIST = ("#main div[role='application']", "#main [role='application']")
ROW_SEL = "[role='row']"
OUT_MARK = "[data-id^='true_']"     # WhatsApp encodes direction in data-id:
IN_MARK = "[data-id^='false_']"     # true_ = outgoing, false_ = incoming
STATUS_ICON = "[data-icon^='msg-']"

DISMISS_LABELS = re.compile(
    r"^\s*(continue|ok|okay|got it|not now|later|maybe later|skip|dismiss|close|no thanks)\s*$",
    re.I,
)

ZERO_WIDTH = re.compile("[\u200b-\u200f\ufeff]")


class ContactNotFound(Exception):
    """Raised when neither search nor the direct link can reach a contact."""


# ----------------------------------------------------------------------------
# Text helpers
# ----------------------------------------------------------------------------

def norm(s):
    """Strip zero-width marks and normalise the non-breaking spaces WhatsApp
    sprinkles through its markup."""
    return ZERO_WIDTH.sub("", (s or "").replace("\u00a0", " ")).strip()


def strip_pictographs(s):
    """Emoji render as <img alt="..."> inside a bubble but are real codepoints in
    the Excel string, so drop them from both sides before comparing."""
    return re.sub(r"\s+", " ", "".join(c for c in (s or "") if ord(c) < 0x2190)).strip()


def probe_from(message, n=40):
    """A substring of the message that is safe to look for in rendered text.

    Playwright's text engine joins <br> with nothing and ignores <img alt>, so
    only the first line, with emoji removed, is reliably matchable.
    """
    first = norm((message or "").splitlines()[0] if message else "")
    return strip_pictographs(first)[:n]


def human_pause(low=2.0, high=5.0):
    """Random 2-5s delay between actions so the traffic does not look robotic."""
    time.sleep(random.uniform(low, high))


def safe_filename(*parts):
    raw = "_".join(str(p) for p in parts if p not in (None, ""))
    return re.sub(r"[^A-Za-z0-9._-]+", "_", raw)[:80] or "contact"


def first_present(page, selector_group):
    """Return the first selector in a comma group that actually matches."""
    for sel in [s.strip() for s in selector_group.split(",")]:
        loc = page.locator(sel).first
        try:
            if loc.count():
                return loc
        except Exception:
            pass
    return None


# ----------------------------------------------------------------------------
# Popup handling
# ----------------------------------------------------------------------------

def dismiss_dialog(page):
    """
    Close a WhatsApp feature/promo modal properly.

    Never delete the node from the DOM: the backdrop, focus trap and body
    scroll-lock live outside [role=dialog], so removing the visible box leaves
    an invisible overlay that swallows every later click.
    """
    dialog = page.locator('div[role="dialog"], div[aria-modal="true"]').first
    try:
        if not dialog.is_visible():
            return False
    except Exception:
        return False

    for sel in ('[data-icon="x"]', '[data-icon="x-alt"]', '[data-icon="close"]',
                '[aria-label="Close"]'):
        btn = dialog.locator(sel).first
        try:
            if btn.is_visible():
                btn.click(timeout=2000)
                page.wait_for_timeout(500)
                print("    Popup dismissed (close icon).")
                return True
        except Exception:
            pass

    try:
        btn = dialog.get_by_role("button", name=DISMISS_LABELS).first
        if btn.is_visible():
            btn.click(timeout=2000)
            page.wait_for_timeout(500)
            print("    Popup dismissed (action button).")
            return True
    except Exception:
        pass

    try:
        page.keyboard.press("Escape")
        page.wait_for_timeout(500)
        print("    Popup dismissed (Escape).")
        return True
    except Exception:
        return False


def install_popup_guard(page):
    """
    Hand the dismisser to Playwright so it fires automatically the moment a
    modal blocks an action. WhatsApp raises these asynchronously, often right
    after a chat opens, which no hand-placed call can reliably cover.
    """
    guard = page.locator('div[role="dialog"], div[aria-modal="true"]')
    page.add_locator_handler(guard, lambda *_: dismiss_dialog(page), no_wait_after=True)


# ----------------------------------------------------------------------------
# Message rows
# ----------------------------------------------------------------------------

def msg_list(page):
    for sel in MSG_LIST:
        loc = page.locator(sel).first
        try:
            if loc.count():
                return loc
        except Exception:
            pass
    return page.locator("#main")


def outgoing_rows(page):
    lst = msg_list(page)
    rows = lst.locator(ROW_SEL).filter(has=page.locator(OUT_MARK))
    try:
        if rows.count():
            return rows
    except Exception:
        pass
    return lst.locator(OUT_MARK)   # some builds put data-id on the row itself


def all_rows(page):
    lst = msg_list(page)
    rows = lst.locator(ROW_SEL)
    try:
        if rows.count():
            return rows
    except Exception:
        pass
    return lst.locator(f"{OUT_MARK}, {IN_MARK}")


def row_text(loc):
    """alt-aware text: <img alt="emoji"> contributes nothing to innerText."""
    try:
        return norm(loc.evaluate("""e => {
          const walk = n => {
            if (n.nodeType === 3) return n.textContent;
            if (n.tagName === 'IMG') return n.alt || '';
            if (n.tagName === 'BR') return '\\n';
            return Array.from(n.childNodes).map(walk).join('');
          };
          return walk(e);
        }"""))
    except Exception:
        try:
            return norm(loc.inner_text())
        except Exception:
            return ""


def row_direction(loc):
    try:
        if loc.locator(OUT_MARK).count() or (loc.get_attribute("data-id") or "").startswith("true_"):
            return "out"
        if loc.locator(IN_MARK).count() or (loc.get_attribute("data-id") or "").startswith("false_"):
            return "in"
    except Exception:
        pass
    return "?"


def composer_text(composer):
    try:
        return norm(composer.evaluate("e => e.innerText.replace(/\\u200b/g,'')"))
    except Exception:
        return ""


def composer_drained(composer, probe):
    """True when the MESSAGE is gone from the box.

    Not the same as "the box is empty": WhatsApp puts its "Type a message"
    placeholder back after sending, so an emptiness test reports false.
    """
    text = strip_pictographs(composer_text(composer)).lower()
    return bool(probe) and probe.lower() not in text


# ----------------------------------------------------------------------------
# Evidence -- always captured, success or failure
# ----------------------------------------------------------------------------

def dump_diagnostics(page, path):
    """Record what the message area actually looks like, so a selector that has
    drifted can be fixed from the report instead of guessed at."""
    try:
        data = page.evaluate("""() => {
          const main = document.querySelector('#main');
          const q = s => document.querySelectorAll(s).length;
          const rows = main ? main.querySelectorAll("[role='row']") : [];
          const cls = new Set(), icons = new Set(), ids = [];
          rows.forEach(r => {
            r.classList.forEach(c => cls.add(c));
            r.querySelectorAll('[data-icon]').forEach(n => icons.add(n.getAttribute('data-icon')));
            const d = r.querySelector('[data-id]');
            if (d && ids.length < 5) ids.push(d.getAttribute('data-id'));
          });
          return {
            url: location.href,
            counts: {
              'div.message-out': q('#main div.message-out'),
              "[role=row]": rows.length,
              "[role=application]": q("#main [role='application']"),
              "[data-id^=true_]": q("#main [data-id^='true_']"),
              "[data-icon^=msg-]": q("#main [data-icon^='msg-']"),
            },
            row_classes: [...cls].slice(0, 60),
            data_icons: [...icons],
            data_id_samples: ids,
            main_html_sample: main ? main.innerHTML.slice(0, 4000) : null,
          };
        }""")
    except Exception as e:
        data = {"diagnostic_error": f"{type(e).__name__}: {e}"}
    try:
        with open(path, "w", encoding="utf-8") as f:
            json.dump(data, f, indent=2, ensure_ascii=False)
    except Exception:
        return {}
    return data


def capture_evidence(page, shot_path, diag_path=None):
    """
    Screenshot no matter what. locator('#main').screenshot() waits the full
    30s default and then raises if #main is gone, which previously meant a
    failed contact produced no evidence at all -- so it is capped and falls
    back to a whole-page shot.
    """
    out = {"screenshot": "", "diagnostics": ""}
    try:
        main = page.locator("#main")
        target = main if main.count() else page
        target.screenshot(path=shot_path, timeout=5000)
        out["screenshot"] = shot_path
    except Exception:
        try:
            page.screenshot(path=shot_path)
            out["screenshot"] = shot_path
        except Exception:
            pass
    if diag_path:
        dump_diagnostics(page, diag_path)
        out["diagnostics"] = diag_path
    return out


# ----------------------------------------------------------------------------
# Open a chat
# ----------------------------------------------------------------------------

def wait_for_composer(page, timeout=45.0):
    """Wait for the "Type a message" box, clearing modals that appear meanwhile."""
    deadline = time.time() + timeout
    while time.time() < deadline:
        box = first_present(page, COMPOSER)
        if box is not None:
            try:
                if box.is_visible():
                    return box
            except Exception:
                pass
        dismiss_dialog(page)
        page.wait_for_timeout(500)
    raise ContactNotFound("Message box never appeared - chat did not open.")


def header_text(page):
    try:
        return norm(page.locator("#main header").first.inner_text(timeout=3000))
    except Exception:
        return ""


def header_matches(page, name, digits):
    """Confirm the open chat is the intended one before typing into it."""
    hdr = header_text(page)
    if not hdr:
        return False, ""
    if name and name.lower() in hdr.lower():
        return True, hdr
    hdr_digits = re.sub(r"\D", "", hdr)
    tail = digits[-10:] if digits else ""
    if tail and tail in hdr_digits:
        return True, hdr
    return False, hdr


def open_by_search(page, query, name, digits):
    """
    Primary path: search the sidebar by name or number, as the brief requires.
    Raises ContactNotFound if the search yields nothing usable.
    """
    dismiss_dialog(page)
    search = first_present(page, SEARCH_BOX)
    if search is None:
        raise ContactNotFound("Search box not found in the sidebar.")

    search.click()
    page.keyboard.press("ControlOrMeta+a")
    page.keyboard.press("Backspace")
    page.wait_for_timeout(400)
    page.keyboard.type(query, delay=60)
    page.wait_for_timeout(1800)          # let the result list settle

    rows = page.locator(RESULT_ROW)
    try:
        rows.first.wait_for(state="visible", timeout=8000)
    except Exception:
        raise ContactNotFound(f"Search returned no results for {query!r}.")

    rows.first.click()
    composer = wait_for_composer(page)

    ok, hdr = header_matches(page, name, digits)
    if not ok:
        # A silent miss leaves the PREVIOUS chat open, so never type here.
        raise ContactNotFound(f"Search opened the wrong chat (header: {hdr!r}).")
    return composer, hdr


def open_by_link(page, digits, message):
    """
    Fallback for numbers that are not saved as contacts, which sidebar search
    cannot find. The URL fixes the recipient, so the chat is correct by
    construction, and WhatsApp pre-fills the composer itself.
    """
    url = f"https://web.whatsapp.com/send?phone={digits}&text={quote(message)}"
    page.goto(url, wait_until="domcontentloaded")
    page.wait_for_selector("#main, div[role='dialog']", timeout=60000)
    composer = wait_for_composer(page)
    return composer, header_text(page)


# ----------------------------------------------------------------------------
# Send + verify
# ----------------------------------------------------------------------------

def snapshot_before(page, composer, probe):
    return {
        "out_count": outgoing_rows(page).count(),
        "composer_filled": not composer_drained(composer, probe),
    }


def send_message(page, composer, message, probe):
    composer.click()
    page.wait_for_timeout(300)

    current = strip_pictographs(composer_text(composer)).lower()
    if probe.lower() not in current:
        page.keyboard.press("ControlOrMeta+a")
        page.keyboard.press("Backspace")
        page.keyboard.type(message, delay=20)   # real key events into the focused box
        page.wait_for_timeout(500)

    btn = first_present(page, SEND_BTN)
    clicked = False
    if btn is not None:
        try:
            btn.click(timeout=4000)
            clicked = True
        except Exception:
            pass
    if not clicked:
        composer.press("Enter")     # aria-label is localised; icon names drift


def verify_send(page, composer, message, before, timeout=20.0):
    """
    Confirm delivery by OR-ing independent signals, none of which depends on a
    CSS class surviving. `composer_cleared` alone is treated as weak because
    the pre-filled path starts with text already in the box.
    """
    probe = probe_from(message)
    verdict = {"probe": probe, "signals": [], "debug": {}}
    deadline = time.time() + timeout
    last = {}

    while time.time() < deadline:
        fired, dbg = [], {}
        try:
            rows = outgoing_rows(page)
            n = rows.count()
            dbg["out_count"] = n
            if n > before["out_count"]:
                fired.append("row_count_increased")
            if n:
                newest = rows.last
                text = row_text(newest)
                dbg["newest_text"] = text[:80]
                if probe and probe.lower() in strip_pictographs(text).lower():
                    fired.append("text_in_newest_row")
                icon = newest.locator(STATUS_ICON).first
                if icon.count():
                    dbg["icon"] = icon.get_attribute("data-icon")
                    fired.append("delivery_icon")
            if before["composer_filled"] and composer_drained(composer, probe):
                fired.append("composer_cleared")
        except Exception as e:
            dbg["error"] = f"{type(e).__name__}: {e}"

        last = dbg
        strong = [s for s in fired if s != "composer_cleared"]
        if strong:
            verdict["signals"], verdict["debug"] = fired, dbg
            return True, verdict
        if fired:
            verdict["signals"] = fired
        page.wait_for_timeout(400)

    verdict["debug"] = last
    weak_only = verdict["signals"] == ["composer_cleared"] and before["composer_filled"]
    return weak_only, verdict


# ----------------------------------------------------------------------------
# Smart data extraction
# ----------------------------------------------------------------------------

def last_messages(page, limit=3):
    """Last `limit` bubbles in the thread, tagged with direction, plus the last
    `limit` incoming ones on their own."""
    rows = all_rows(page)
    try:
        total = rows.count()
    except Exception:
        return [], []

    recent, incoming = [], []
    for i in range(max(0, total - limit), total):
        node = rows.nth(i)
        direction = row_direction(node)
        text = row_text(node)
        if text:
            recent.append(f"[{direction}] {text}")

    for i in range(total - 1, -1, -1):
        if len(incoming) >= limit:
            break
        node = rows.nth(i)
        if row_direction(node) == "in":
            text = row_text(node)
            if text:
                incoming.append(text)
    incoming.reverse()
    return recent, incoming


# ----------------------------------------------------------------------------
# Load contacts
# ----------------------------------------------------------------------------

contacts_file = next((f for f in CONTACTS_CANDIDATES if os.path.exists(f)), None)
if contacts_file is None:
    raise SystemExit(f"None of {CONTACTS_CANDIDATES} found in {os.getcwd()}")

# dtype=str keeps a number like 919xxxxxxxxx from becoming "919xxxxxxxxx.0" the moment one
# Phone cell is blank and pandas promotes the column to float.
df = pd.read_excel(contacts_file, dtype=str).fillna("")
df.columns = [str(c).strip() for c in df.columns]
report_data = []
print(f"Loaded {len(df)} contacts from {contacts_file}\n")


# ----------------------------------------------------------------------------
# Run
# ----------------------------------------------------------------------------

with sync_playwright() as p:
    browser = p.chromium.launch_persistent_context(
        SESSION_DIR,
        headless=False,
        channel="msedge",          # change to "chrome" for Google Chrome
        no_viewport=True,
        chromium_sandbox=True,
        ignore_default_args=["--no-sandbox", "--enable-automation"],
        args=[
            "--start-maximized",
            "--disable-blink-features=AutomationControlled",
            "--test-type",
        ],
    )

    browser.add_init_script(
        "Object.defineProperty(navigator, 'webdriver', {get: () => undefined});"
    )

    page = browser.pages[0] if browser.pages else browser.new_page()
    install_popup_guard(page)

    print("Opening WhatsApp Web...")
    page.goto("https://web.whatsapp.com")

    print("Waiting for WhatsApp Web to load (scan the QR code if prompted)...")
    page.wait_for_selector("#pane-side", timeout=180000)
    print("Login confirmed!\n")

    dismiss_dialog(page)
    page.wait_for_timeout(2000)

    for index, row in df.iterrows():
        name = str(row.get("Name", "")).strip()
        phone = str(row.get("Phone", "")).strip()
        digits = re.sub(r"\D", "", phone)
        template = str(row.get("Message") or "Hi {name}!")
        message = template.replace("{name}", name)
        probe = probe_from(message)

        query = phone if phone else name
        print(f"[{index + 1}/{len(df)}] {name} ({query or 'no identifier'})")

        stem = safe_filename(index + 1, name, digits)
        entry = {
            "name": name,
            "phone": phone,
            "status": "Failed",
            "message_sent": "",
            "last_3_messages": [],
            "last_3_incoming": [],
            "chat_header": "",
            "opened_via": "",
            "verify_signals": [],
            "screenshot": "",
            "diagnostics": "",
            "error": "",
        }

        try:
            if not (digits or name):
                raise ContactNotFound("Row has neither a name nor a phone number.")

            # 1. Open the chat -- search first, as the brief requires.
            composer, hdr, opened_via = None, "", ""
            try:
                composer, hdr = open_by_search(page, query, name, digits)
                opened_via = "search"
            except ContactNotFound as search_err:
                print(f"    Search failed ({search_err}); trying direct link.")
                if not digits:
                    raise
                composer, hdr = open_by_link(page, digits, message)
                opened_via = "direct-link"

            entry["chat_header"] = hdr
            entry["opened_via"] = opened_via
            print(f"    Chat opened via {opened_via}: {hdr.splitlines()[0] if hdr else '?'}")
            human_pause()

            # 2. Send, then confirm it actually landed.
            before = snapshot_before(page, composer, probe)
            send_message(page, composer, message, probe)
            human_pause()
            sent, verdict = verify_send(page, composer, message, before)
            entry["verify_signals"] = verdict["signals"]

            # 3. Evidence is captured either way, so a failure is still diagnosable.
            shot = os.path.join(SHOT_DIR, f"{stem}.png")
            diag = None if sent else os.path.join(DIAG_DIR, f"{stem}.json")
            ev = capture_evidence(page, shot, diag)
            entry["screenshot"] = ev["screenshot"]
            entry["diagnostics"] = ev["diagnostics"]

            # 4. Extract the last 3 messages from the thread.
            recent, incoming = last_messages(page, 3)
            entry["last_3_messages"] = recent
            entry["last_3_incoming"] = incoming

            if sent:
                entry["status"] = "Success"
                entry["message_sent"] = message
                print(f"    Sent and confirmed via {', '.join(verdict['signals'])}")
            else:
                entry["error"] = (
                    "Could not confirm the message was sent. "
                    f"Debug: {verdict.get('debug')}"
                )
                print(f"    Not confirmed. Diagnostics: {entry['diagnostics']}")

        except Exception as err:
            print(f"    Failed: {err}")
            entry["error"] = f"{type(err).__name__}: {err}"
            try:
                ev = capture_evidence(
                    page,
                    os.path.join(SHOT_DIR, f"{stem}_error.png"),
                    os.path.join(DIAG_DIR, f"{stem}_error.json"),
                )
                entry["screenshot"] = ev["screenshot"]
                entry["diagnostics"] = ev["diagnostics"]
                page.keyboard.press("Escape")
                page.wait_for_timeout(400)
                dismiss_dialog(page)
            except Exception:
                pass

        report_data.append(entry)
        human_pause()      # 2-5s between contacts

    browser.close()


# ----------------------------------------------------------------------------
# Reports
# ----------------------------------------------------------------------------

json_path = f"whatsapp_report_{today}.json"
with open(json_path, "w", encoding="utf-8") as f:
    json.dump(report_data, f, indent=2, ensure_ascii=False)
print(f"\n[REPORT] Saved: {json_path}")


from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

excel_rows = [{
    "Name": i["name"],
    "Phone": i["phone"],
    "Status": i["status"],
    "Opened Via": i["opened_via"],
    "Chat Header": i["chat_header"],
    "Message Sent": i["message_sent"],
    "Last 3 Messages": "\n".join(i["last_3_messages"]),
    "Last 3 Incoming": "\n".join(i["last_3_incoming"]),
    "Confirmed By": ", ".join(i["verify_signals"]),
    "Screenshot": i["screenshot"],
    "Diagnostics": i["diagnostics"],
    "Error": i["error"],
} for i in report_data]

# width, horizontal alignment, wrap
COLUMN_STYLE = {
    "Name":            (20, "left",   False),
    "Phone":           (18, "left",   False),
    "Status":          (11, "center", False),
    "Opened Via":      (13, "center", False),
    "Chat Header":     (22, "left",   True),
    "Message Sent":    (42, "left",   True),
    "Last 3 Messages": (52, "left",   True),
    "Last 3 Incoming": (38, "left",   True),
    "Confirmed By":    (26, "left",   True),
    "Screenshot":      (30, "left",   False),
    "Diagnostics":     (26, "left",   False),
    "Error":           (46, "left",   True),
}

HEADER_FILL = PatternFill("solid", fgColor="128C7E")     # WhatsApp teal
HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)
STRIPE_FILL = PatternFill("solid", fgColor="F4F7F6")
OK_FILL = PatternFill("solid", fgColor="D5F5E3")
BAD_FILL = PatternFill("solid", fgColor="FADBD8")
OK_FONT = Font(bold=True, color="1E8449")
BAD_FONT = Font(bold=True, color="B03A2E")
EDGE = Side(style="thin", color="D5DBDB")
BORDER = Border(left=EDGE, right=EDGE, top=EDGE, bottom=EDGE)

excel_path = f"whatsapp_report_{today}.xlsx"
frame = pd.DataFrame(excel_rows)

with pd.ExcelWriter(excel_path, engine="openpyxl") as writer:
    frame.to_excel(writer, index=False, sheet_name="Report")
    sheet = writer.sheets["Report"]
    columns = list(frame.columns)

    # Header band
    sheet.row_dimensions[1].height = 30
    for idx, name in enumerate(columns, start=1):
        cell = sheet.cell(row=1, column=idx)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER
        width, _, _ = COLUMN_STYLE.get(name, (20, "left", True))
        sheet.column_dimensions[get_column_letter(idx)].width = width

    # Body: top-aligned so wrapped cells read from the first line down
    for r in range(2, len(frame) + 2):
        striped = (r % 2 == 0)
        for idx, name in enumerate(columns, start=1):
            cell = sheet.cell(row=r, column=idx)
            _, horiz, wrap = COLUMN_STYLE.get(name, (20, "left", True))
            cell.alignment = Alignment(horizontal=horiz, vertical="top", wrap_text=wrap)
            cell.border = BORDER
            if name == "Phone":
                cell.number_format = "@"      # keep the leading + instead of a number
            if name == "Status":
                if cell.value == "Success":
                    cell.fill, cell.font = OK_FILL, OK_FONT
                else:
                    cell.fill, cell.font = BAD_FILL, BAD_FONT
            elif striped:
                cell.fill = STRIPE_FILL

    sheet.freeze_panes = "A2"
    if len(frame):
        sheet.auto_filter.ref = f"A1:{get_column_letter(len(columns))}{len(frame) + 1}"

    # Summary sheet
    total = len(report_data)
    sent = sum(1 for i in report_data if i["status"] == "Success")
    summary = pd.DataFrame([
        {"Metric": "Run date", "Value": today},
        {"Metric": "Contacts processed", "Value": total},
        {"Metric": "Messages sent", "Value": sent},
        {"Metric": "Failed", "Value": total - sent},
        {"Metric": "Success rate", "Value": f"{(sent / total * 100):.0f}%" if total else "n/a"},
        {"Metric": "Screenshots folder", "Value": os.path.abspath(SHOT_DIR)},
    ])
    summary.to_excel(writer, index=False, sheet_name="Summary")
    ssheet = writer.sheets["Summary"]
    ssheet.column_dimensions["A"].width = 24
    ssheet.column_dimensions["B"].width = 56
    ssheet.row_dimensions[1].height = 24
    for idx in (1, 2):
        cell = ssheet.cell(row=1, column=idx)
        cell.fill, cell.font = HEADER_FILL, HEADER_FONT
        cell.alignment = Alignment(horizontal="left", vertical="center")
        cell.border = BORDER
    for r in range(2, len(summary) + 2):
        for idx in (1, 2):
            cell = ssheet.cell(row=r, column=idx)
            cell.alignment = Alignment(horizontal="left", vertical="center")
            cell.border = BORDER
            if idx == 1:
                cell.font = Font(bold=True)

print(f"[REPORT] Saved: {excel_path}")

ok = sum(1 for i in report_data if i["status"] == "Success")
print(f"\nDone: {ok}/{len(report_data)} sent. Screenshots in {os.path.abspath(SHOT_DIR)}")
