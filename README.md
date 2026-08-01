# NoteToSelf

A self organizing and cleaning to do list that is updated via text message

NoteToSelf is a Google Apps Script that turns a google voice number into a capture
inbox. You text your Google Voice number, and the script reads the message and routes it 
the right place in your Google Sheets — no app to open, no list to
maintain by hand.

Routing is driven by a keyword and simple punctuation system. The colon denotes the main 
routing keyword, brackets denote sub categories. 

| You text | Where it lands |
|---|---|
| `to do: renew passport by friday` | TO DO tab, with the due date parsed out |
| `buy: milk [costco], eggs` | Groceries sheet, one tab per store |
| `to use: half a bag of spinach` | "Foodstuff To Use" tab |
| `event: dentist 3/14 at 2pm` | A Google Calendar event (recurring supported) |
| `gift: bluetooth speaker for Dad, birthday` | GIFT TRACKING, with a "purchase by" date |
| `read: Project Hail Mary` / `watch: Andor` | READ AND WATCH LIST, auto-categorized |
| `app ideas: [note to self] add subcategories` | PROJECTS, grouped by project and subcategory |
| anything with no keyword | GENERAL NOTES |

Projects that accumulate enough rows get promoted to their own tab
automatically. On weekday mornings it emails you a digest of everything
outstanding, plus a separate reminder when a gift needs buying soon.

Setup is a config spreadsheet: your sheet IDs, your stores and their
shorthand triggers, your recurring events, and an allowlist of phone numbers
permitted to write to it. `NoteToSelf_Config_Template.xlsx` is a blank
version of that workbook; `NoteToSelf_Documentation.docx` is the full setup
and usage guide.
