# Inbox Radar

Spot what matters in your inbox. Fast, **read-only** mail search and follow-up tool for classic (desktop) Outlook on Windows.
The app starts in English, or Turkish on Turkish Windows; switch the language at the top right.

## What it does
- Searches all your Outlook mails (inbox, sent, archives) **in seconds**, even by part of a word.
- Ready-made lists on the left:
  - **✉ Unread**: unread in Outlook. Shown in bold; follows Outlook when you read a mail there (one way, Outlook is never changed)
  - **🗂 Groups**: mails grouped by person, address, company, subject, month or folder, in two levels (e.g. person → month). Double-click a mail to go to it
  - **★ Personal**: you are in To, few recipients, not a bulk/system mail (@ = your name is mentioned)
  - **↩ Awaiting my reply**: personal mails with a question/request you have not answered
  - **⏳ No reply yet**: your questions with no answer for 2+ days
  - **⚑ Actions**: mails you flagged, with due date and note
  - **📅 Upcoming**: upcoming meetings; select one to see related mails (meeting prep)
  - **📝 Mails with notes**, **🤖 AI history**, **🏷 Tags**, **💾 Saved searches**, **👤 People** (double-click a person to see the mails from them)
  - **↺ Removed by me**: what you removed from lists, to restore it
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

Right-click: action, note, tag, "remove from this list", only this sender, this thread, send to AI.

## Safety
- **Changes nothing in Outlook**: no deleting, moving, marking read or sending.
- **Sends no data over the internet itself.** "Send to AI" copies to the clipboard; "Send to desktop app" only pastes into the app you chose, after you confirm.
- Data stays on your computer only: `%LOCALAPPDATA%\Inbox Radar`
  To remove the program, delete the exe and that folder.
- Stores mail text only, never attachments (attachment copies made for the AI are temporary; Inbox Radar deletes them after an hour). When sending to AI you may choose to include attachment text (Word, Excel, PowerPoint, PDF), read temporarily.
- The exe is unsigned, so Windows may show "unknown publisher" ("More info" → "Run anyway").

## Run from source / build the exe
- With Python 3.10+ and `pip install pywin32 openpyxl` (optional, for attachment text: `python-docx python-pptx pypdf`), run `Inbox Radar - Arama Penceresi.pyw` directly.
- `Inbox Radar - Exe Yap.bat` builds `Cikti\Inbox Radar.exe` in a temporary clean environment.
