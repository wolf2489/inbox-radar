# Inbox Radar

Spot what matters in your inbox. Fast, **read-only** mail search and follow-up tool for classic (desktop) Outlook on Windows.
The app starts in English, or Turkish on Turkish Windows; switch the language at the top right.

## What it does
- Searches all your Outlook mails (inbox, sent, archives) **in seconds**, even by part of a word.
- **☀ Today**: opens by itself the first time each day: new personal mails, who is waiting for your reply, what is due, and the numbers of the last 7 days.
- Ready-made lists on the left:
  - **Unread**: unread in Outlook. Shown in bold; follows Outlook when you read a mail there (one way, Outlook is never changed)
  - **Personal** (★): you are in To, few recipients, not a bulk/system mail (@ = your name is mentioned)
  - **Groups**: mails grouped by person, address, company, subject, month or folder, in two levels (e.g. person → month). Double-click a mail to go to it
  - **Transmittals / docs**: mails with a document or transmittal number in the subject. The same mail received through several mailboxes is one row; replies and comments stay separate. Click a number inside any mail to see its whole history
  - **Attachments**: files that came with your mails (Excel, PDF, Word, Zip…), by name, sender and date
  - **Correspondence**: which letter answers which. Letters, official e-mails, transmittals, TQs and minutes are linked by the numbers in their subject and text, and shown as a chain with the reply date or the due date. Filter by type, status, writer and period; export to Excel. "No reply found" is a hint, not proof: the reply may not have reached your mailbox
  - **Awaiting my reply**: personal mails with a question/request you have not answered
  - **No reply yet**: your questions with no answer for 2+ days. "Follow-up" opens a ready reminder in Outlook; you press Send
  - **Snoozed**: mails you put off (tomorrow, Monday, a date). They come back to the list on that day
  - **Actions**: mails you flagged, with due date and note
  - **Mails with notes**, **AI history**, **Tags**, **Saved searches**
  - **People**: click a person for a card: what they wait for, what you wait for, recent subjects
  - **Removed by me**: what you removed from lists, to restore it
- **One by one**: hides the list and shows the mails in turn: open, snooze, add to actions, remove, next.
- **Quiet**: hides system and shared-mailbox mails from All mails. Personal mails always stay visible.
- **Tables** inside mails are shown in rows and columns, also in quoted mails (read from Outlook when you open the mail, so Outlook must be running).
- Long signatures, disclaimers and "external mail" warnings are folded in the mail view; click to open.
- **Backup**: your notes, tags, actions and saved searches are saved once a day (last 30 kept), to a folder you choose. Restore only adds what is missing.
- **Quoted mails** in a thread are separated, with sender and date on top. Click to fold; long To/CC lists are shortened. Display only.
- Right-click → **All mails on this subject**: everything received and sent on that subject, in date order.
- Write a **note** on any mail. "Draft reply" opens it as an Outlook reply window; it **never sends**, you press Send.
- **📊 Export to Excel**: the listed mails with notes and tags.
- **Send to AI**: cleans the selected mails (signatures, disclaimers, repeats) and copies them to the clipboard, with templates for summary, action list or reply draft.
  - **📎 Copy attachments**: puts the attachment files on the clipboard, so Ctrl+V adds them in the AI chat.
  - **🚀 Send to desktop app**: picks the AI apps installed on your PC (ChatGPT, Claude, Copilot, Gemini…, or any app you add). After you confirm what will be sent, it opens a new chat (Claude, ChatGPT; other apps use the open chat), pastes the attachments and text and presses Enter. It stops if another window comes to the front.
  - **🤖 AI history**: press Copy under the AI's answer and Inbox Radar saves it next to what you sent. Kept until you delete it.

## Requirements
- Windows + classic Outlook (desktop). Does not work with new Outlook / Outlook on the web.
- **No installation and no admin rights** needed.

## Getting started
1. Download `Inbox Radar.exe` from [Releases](../../releases) and put it in any folder.
2. With Outlook open, double-click the exe.
3. Press **Update now**. The first run reads all mails (a few minutes up to half an hour). After that only new mails are added.
4. Choose **Live** to let it add new mails in the background.

## Search
| Syntax | Example | Meaning |
|---|---|---|
| space = AND | `report invoice` | both words |
| comma = OR | `report, rapor` | either word |
| `-word` | `-cancel` | without this word |
| `"quotes"` | `"meeting notes"` | exact phrase |
| `field:word` | `from:name subject:plan attachment:pdf` | only that field |
| `not:word` | `not:price` | in your own notes |

Right-click: action, note, snooze, tag, "remove from this list", filter, person card, document history, send to AI.

## Safety
- **Changes nothing in Outlook**: no deleting, moving, marking read or sending.
- **Sends no mail data over the internet itself.** Once a day it only reads the latest version number from GitHub, to tell you about updates (can be switched off under **Info**). "Send to AI" copies to the clipboard; "Send to desktop app" only pastes into the app you chose, after you confirm.
- Data stays on your computer only: `%LOCALAPPDATA%\Inbox Radar` (backups too, unless you choose another folder)
  To remove the program, delete the exe and that folder.
- Stores mail text only, never attachments (attachment copies made for the AI are temporary; Inbox Radar deletes them after an hour). When sending to AI you may choose to include attachment text (Word, Excel, PowerPoint, PDF), read temporarily.
- The exe is unsigned, so Windows may show "unknown publisher" ("More info" → "Run anyway").

## Run from source / build the exe
- With Python 3.10+ and `pip install pywin32 openpyxl` (optional, for attachment text: `python-docx python-pptx pypdf`), run `Inbox Radar - Arama Penceresi.pyw` directly.
- `Inbox Radar - Exe Yap.bat` builds `Cikti\Inbox Radar.exe` in a temporary clean environment.

---
© 2026 Taha Musal. All rights reserved.
