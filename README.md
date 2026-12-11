# Google Sheets Row Highlighter

An Apps Script that highlights the row of the cell you select, on every tab, and restores its original colors when you move away. Colors you apply yourself while a row is highlighted are kept.

There is nothing to configure: no tab names, folder IDs or other settings.

<img width="1917" height="842" alt="A blank Google Sheet with the selected row highlighted in light yellow" src="https://github.com/user-attachments/assets/d353d386-e3ea-4f5a-b485-09c3a3febb0e" />

## Setup

1. In your spreadsheet, open **Extensions > Apps Script**.
2. Replace everything there with the contents of [`Code.gs`](Code.gs) and click **Save**.
3. Reload the spreadsheet tab once (**F5**, or **Cmd+R** on a Mac).
4. Wait about half a minute, then click a cell.

You do not need to press **Run** in the script editor.

## If nothing happens

- A spreadsheet that was already open when you saved the code does not pick it up. Reload it.
- The script can take a while to attach after a reload. Wait, click another cell, and reload again if needed.
- Check that the code is saved in the script project opened from that same spreadsheet.

## Behaviour

- Works on all tabs, including a blank spreadsheet.
- Frozen header rows are never highlighted.
- Each tab remembers its own highlighted row, so a tab you leave keeps its highlight until you select another row there.
- The highlight can lag your click by a second or two.

## Limits

- One highlight record is kept per tab, so several people clicking at once can disturb each other's highlights.
- While a row is highlighted, the highlight covers any color already on its cells. The color returns when you leave.
- The highlight color is `#ffd967`, one shade off Light Yellow 1 (`#ffd966`), so your own Light Yellow 1 fills are kept.
