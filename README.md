# Google Sheets Row Highlighter

An Apps Script that highlights the row you have selected and restores its original colors when you move away. Colors you apply yourself while a row is highlighted are kept.

## Setup

1. In your spreadsheet, open **Extensions > Apps Script**.
2. Paste the contents of `Code.gs` and set `SHEET_NAME` to your tab's name.
3. Save, then reload the spreadsheet.

## Settings

| Constant | Meaning | Default |
|---|---|---|
| `SHEET_NAME` | Tab to watch | `Sheet1` |
| `START_ROW` | First row that can be highlighted | `2` |
| `HIGHLIGHT_COLOR` | Row highlight color | `#ffd967` |

## Limits

- One highlight record is kept per tab, so several people clicking at once can disturb each other's highlights.
- While a row is highlighted, the highlight covers any color already on its cells; it returns when you leave.
- Filling a cell with exactly `HIGHLIGHT_COLOR` while its row is highlighted is treated as part of the highlight.

- <img width="1917" height="842" alt="image" src="https://github.com/user-attachments/assets/d353d386-e3ea-4f5a-b485-09c3a3febb0e" />

