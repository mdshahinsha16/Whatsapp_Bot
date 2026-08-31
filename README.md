# WhatsApp Message Sender & Smart Data Extractor

A browser-automation bot built with **Python** and **Playwright** that drives a real WhatsApp Web session the way a person would. It reads a contact list from Excel, searches each contact, sends a personalised message, confirms the message actually reached the thread, captures a screenshot as evidence, extracts recent conversation history, and writes a dated JSON + Excel report.

---

## Table of Contents

- [Overview](#overview)
- [Key Features](#key-features)
- [Workflow Architecture](#workflow-architecture)
- [Requirements & Installation](#requirements--installation)
- [Input File Format](#input-file-format)
- [Usage](#usage)
- [Script Breakdown & Operation](#script-breakdown--operation)
  - [Phase 1: Session & Login](#phase-1-session--login)
  - [Phase 2: Opening the Chat](#phase-2-opening-the-chat)
  - [Phase 3: Sending the Message](#phase-3-sending-the-message)
  - [Phase 4: Delivery Verification](#phase-4-delivery-verification)
  - [Phase 5: Evidence & Extraction](#phase-5-evidence--extraction)
  - [Phase 6: Reporting](#phase-6-reporting)
- [Output Files](#output-files)
- [Reliability Design](#reliability-design)
- [Configuration & Customization](#configuration--customization)
- [Troubleshooting](#troubleshooting)
- [Limitations & Notes](#limitations--notes)

---

## Overview

Manually sending the same personalised message to dozens of contacts is slow and error-prone, and naive automation tends to fail silently — reporting success while nothing was actually delivered.

This project addresses that directly. Rather than assuming a click worked, the bot **proves** delivery by checking the conversation thread itself, and captures a screenshot on every outcome so a failed run is still diagnosable.

The sequence per contact:

1. Search the sidebar by name or number (falling back to a direct chat link when search cannot find the contact).
2. Confirm the opened conversation is the intended one before typing a single character.
3. Type and send a personalised message, substituting `{name}` with the contact's name.
4. Verify the message actually appeared in the thread.
5. Screenshot the conversation.
6. Extract the last 3 messages from the thread.
7. Record everything in a dated JSON and a formatted Excel workbook.

---

## Key Features

- **Verified Delivery, Not Assumed.** Four independent signals are OR-ed together to confirm a send. The bot never reports "Success" merely because a click did not raise an error.
- **Automatic Popup Dismissal.** WhatsApp's feature and promo modals are intercepted by Playwright's locator handler, so they are cleared the instant they block an action rather than at a few hand-placed checkpoints.
- **Evidence On Every Path.** A screenshot is written for success, failed verification, and unexpected errors alike. Failures additionally dump a diagnostics JSON describing the live DOM.
- **Selector Drift Resistance.** WhatsApp obfuscates and renames its CSS classes without notice. Every element is located through a fallback chain built on stable attributes (`role=`, `data-id`, `data-icon`) rather than class names.
- **Recipient Confirmation.** The conversation header is checked against the intended contact before typing, so a search that silently matches nothing cannot send a message into the previous chat.
- **Human-Like Pacing.** Randomised 2–5 second delays between actions keep traffic patterns from looking robotic.
- **Persistent Login.** The browser profile is stored on disk, so the QR code only needs scanning once.
- **Formatted Reporting.** A styled Excel workbook with a frozen header, autofilter, colour-coded status, wrapped text columns, and a separate Summary sheet.

---

## Workflow Architecture

```
[Start]
   │
   ▼
[Read contacts.xlsx] ──► Name / Phone / Message template
   │
   ▼
[Launch persistent browser] ──► reuses saved session (QR on first run only)
   │
   ▼
[Wait for #pane-side] ──────► login confirmed
   │
   ▼
┌──────────── FOR EACH CONTACT ─────────────┐
│                                            │
│  [Search sidebar by name or number]        │
│         │                                  │
│         ├── found ──► [Verify chat header] │
│         │                                  │
│         └── not found ──► [Direct link]    │
│                              (unsaved nums)│
│         ▼                                  │
│  [Snapshot thread state]                   │
│         ▼                                  │
│  [Type message + click Send]               │
│         ▼                                  │
│  [Verify delivery: 4 signals]              │
│         ▼                                  │
│  [Screenshot]  ◄── always runs             │
│         ▼                                  │
│  [Extract last 3 messages]                 │
│         ▼                                  │
│  [Random 2-5s pause]                       │
└────────────────────────────────────────────┘
   │
   ▼
[Write JSON report] ──► whatsapp_report_YYYY-MM-DD.json
   │
   ▼
[Write Excel report] ─► whatsapp_report_YYYY-MM-DD.xlsx
   │
   ▼
[Close browser]
```

---

## Requirements & Installation

| Component | Version |
| :--- | :--- |
| Python | 3.10+ |
| Playwright | 1.62.0 |
| pandas | 2.3.3 |
| openpyxl | 3.1.5 |
| Browser | Microsoft Edge or Google Chrome |

```bash
pip install playwright pandas openpyxl
python -m playwright install msedge
```

A WhatsApp account on a phone is required for the initial QR-code pairing.

---

## Input File Format

Create `contacts.xlsx` in the same folder as the script. Column names are matched exactly.

| Name | Phone | Message |
| :--- | :--- | :--- |
| Contact One | +91XXXXXXXXXX | Hello {name}, your report is ready! |
| Contact Two | +91XXXXXXXXXX | Hi {name}, thanks for reaching out. |

- **Name** — used for sidebar search and for `{name}` substitution.
- **Phone** — include the country code. Any formatting (`+`, spaces, dashes) is stripped internally.
- **Message** — optional template. `{name}` is replaced with the contact's name. Defaults to `Hi {name}!` when blank.

Either `contacts.xlsx` or `Contacts.xlsx` is accepted.

---

## Usage

```bash
python playwright_assign.py
```

On the **first run**, a browser window opens showing the WhatsApp Web QR code. Scan it with your phone (WhatsApp → Linked devices → Link a device). The session is saved to `wa_session/`, so subsequent runs skip this step.

The script waits up to 3 minutes for login, then processes each contact in turn, printing live progress:

```
Loaded 2 contacts from contacts.xlsx

Opening WhatsApp Web...
Waiting for WhatsApp Web to load (scan the QR code if prompted)...
Login confirmed!

[1/2] Contact One (+91XXXXXXXXXX)
    Chat opened via search: Contact One
    Sent and confirmed via row_count_increased, text_in_newest_row
[2/2] Contact Two (+91XXXXXXXXXX)
    Chat opened via direct-link: Contact Two
    Sent and confirmed via row_count_increased, delivery_icon

[REPORT] Saved: whatsapp_report_YYYY-MM-DD.json
[REPORT] Saved: whatsapp_report_YYYY-MM-DD.xlsx

Done: 2/2 sent. Screenshots in ...\screenshots
```

---

## Script Breakdown & Operation

### Phase 1: Session & Login

The browser launches through `launch_persistent_context` against an absolute `wa_session/` directory, so cookies and local storage survive between runs. Automation fingerprints are reduced via `--disable-blink-features=AutomationControlled` and a `navigator.webdriver` override. The script blocks on `wait_for_selector("#pane-side")` — the chat list sidebar — which is the reliable proof that login completed.

### Phase 2: Opening the Chat

Search is the primary path. The query is typed into the sidebar search box, the result list is awaited, and the first result is clicked. The conversation header is then compared against the contact's name and phone digits.

If the header does not match, or search returns nothing, the bot falls back to a direct chat link. This matters for numbers not saved in your phone's contacts, which sidebar search cannot find. The link fixes the recipient by construction, so the correct chat is guaranteed.

### Phase 3: Sending the Message

The composer is located through a fallback chain and clicked to take focus. Text is entered with real key events rather than a direct DOM insert, because WhatsApp's editor updates its internal state from key handling. The send button is located by icon and aria-label, with Enter as a fallback since aria-labels are localised.

### Phase 4: Delivery Verification

The bot polls for up to 20 seconds, looking for any of four signals:

| Signal | Meaning | Strength |
| :--- | :--- | :--- |
| `row_count_increased` | Outgoing message count grew | Strong |
| `text_in_newest_row` | Message text found in newest bubble | Strong |
| `delivery_icon` | Delivery status tick present | Strong |
| `composer_cleared` | Message text gone from the input box | Weak |

Any **strong** signal confirms delivery immediately. `composer_cleared` alone is accepted only as a last resort, because it is a weaker proof — it says the text left the box, not that it reached the thread.

Text comparison is normalised on both sides: zero-width characters and non-breaking spaces are stripped, emoji are removed (they render as `<img alt>` in bubbles but are real codepoints in the spreadsheet), and only the first line is matched (Playwright's text engine joins line breaks with nothing).

### Phase 5: Evidence & Extraction

`capture_evidence()` runs on every code path with a 5-second cap, falling back to a whole-page screenshot when the conversation pane is unavailable. On failure it also writes a diagnostics JSON containing live element counts, observed row classes, `data-icon` values, and `data-id` samples — enough to repair a drifted selector without guesswork.

The last 3 messages are then read from the thread, tagged by direction, with incoming messages also collected separately.

### Phase 6: Reporting

Two files are written. The JSON holds the complete record; the Excel workbook is a formatted summary with a second Summary sheet carrying run totals.

---

## Output Files

```
Playwright/
├── playwright_assign.py
├── contacts.xlsx
├── wa_session/                        # saved browser profile (QR scanned once)
├── screenshots/
│   ├── 1_Contact_One_<digits>.png
│   └── 2_Contact_Two_<digits>.png
├── diagnostics/                       # written only when a send is unconfirmed
│   └── 2_Contact_Two_<digits>.json
├── whatsapp_report_YYYY-MM-DD.json
└── whatsapp_report_YYYY-MM-DD.xlsx
```

### Excel report columns

| Column | Contents |
| :--- | :--- |
| Name | Contact name from the input sheet |
| Phone | Number, kept as text so the leading `+` survives |
| Status | `Success` (green) or `Failed` (red) |
| Opened Via | `search` or `direct-link` |
| Chat Header | Header text of the conversation that was opened |
| Message Sent | The personalised message, after substitution |
| Last 3 Messages | Recent thread history, direction-tagged |
| Last 3 Incoming | Recent received messages only |
| Confirmed By | Which verification signals fired |
| Screenshot | Path to the captured image |
| Diagnostics | Path to the DOM dump, when one was written |
| Error | Failure reason, when applicable |

The **Summary** sheet reports the run date, contacts processed, messages sent, failures, success rate, and the screenshots folder path.

---

## Reliability Design

**Popups are dismissed, never deleted.** An early approach removed modal nodes from the DOM outright. That fails badly: the backdrop, focus trap, and body scroll-lock live *outside* the dialog element, so removing the visible box leaves an invisible overlay that swallows every subsequent click — and hands the page's framework a node it still owns. The bot instead closes modals the way a user does: close icon, then a dismissive action button, then Escape.

**The popup handler is registered, not called.** `page.add_locator_handler()` lets Playwright re-check for modals before every action, which covers the asynchronous case — a promo appearing between opening a chat and typing into it — that no fixed checkpoint can catch.

**Direction comes from attributes, not classes.** Message direction is read from the `data-id` prefix rather than a CSS class, since class names are obfuscated and change without notice.

**Failure does not cascade.** A contact that fails resets the UI state (Escape, dismiss modals) before the next one begins, so one bad row cannot corrupt the rest of the run.

---

## Configuration & Customization

All tunables sit at the top of `playwright_assign.py`:

| Setting | Purpose |
| :--- | :--- |
| `CONTACTS_CANDIDATES` | Accepted input filenames |
| `SESSION_DIR` | Where the browser profile is stored |
| `SHOT_DIR` / `DIAG_DIR` | Output folders |
| `COMPOSER`, `SEARCH_BOX`, `SEND_BTN` | Element fallback chains |
| `OUT_MARK` / `IN_MARK` | Outgoing / incoming row markers |
| `STATUS_ICON` | Delivery tick selector |

To use Google Chrome instead of Edge, change `channel="msedge"` to `channel="chrome"`.

To adjust pacing, edit `human_pause(low, high)` — the default is 2–5 seconds.

To watch without a visible window, set `headless=True`. This is **not recommended**: WhatsApp Web behaves differently headless, and the QR code cannot be scanned.

---

## Troubleshooting

| Symptom | Cause & Fix |
| :--- | :--- |
| QR code appears every run | `wa_session/` is missing or unwritable. Check the folder is being created next to the script. |
| `Search returned no results` | The contact is not saved on the linked phone. The bot falls back to a direct link automatically; ensure the Phone column has a country code. |
| `Search opened the wrong chat` | Deliberate safety stop — the header did not match. The bot falls back to the direct link rather than messaging the wrong person. |
| Status `Failed`, screenshot present | Check the matching file in `diagnostics/`. The `counts` block shows which selectors matched, indicating which needs updating. |
| `Confirmed By` shows only `composer_cleared` | Delivery was confirmed on the weak signal alone. The strong-signal selectors need refreshing against the current DOM — see the diagnostics dump. |
| Browser closes immediately | Login timed out after 3 minutes. Scan the QR faster or raise the `wait_for_selector` timeout. |
| `ModuleNotFoundError` | Dependencies are installed in a different interpreter than the one running the script. |

---

## Limitations & Notes

- **WhatsApp Web changes without warning.** Selectors are built defensively with fallback chains, but a major redesign may still require updating the constants at the top of the file. The diagnostics dump exists precisely to make that a quick edit rather than an investigation.
- **Automated messaging carries account risk.** WhatsApp's terms prohibit bulk unsolicited messaging. Randomised delays reduce the pattern signature but do not eliminate the risk. Use this on contacts who expect to hear from you, and keep volumes modest.
- **The browser must stay visible and focused-capable.** The script drives a real window; locking the screen or aggressively switching desktops mid-run can interfere with input events.
- **One message per contact per run.** The script does not deduplicate against previous runs — re-running sends again.
- **Extraction is thread-limited.** Only messages currently rendered in the conversation are readable. WhatsApp virtualises long histories, so very old messages are not retrievable without scrolling.

---

## Project Structure

```
playwright_assign.py     Single-file bot (all logic)
contacts.xlsx            Input contact list
README.md                This document
```
