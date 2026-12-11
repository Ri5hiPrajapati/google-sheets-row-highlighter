// Highlights the selected row in Light Yellow 1 and restores its colors when you leave.
// Colors you apply yourself while a row is highlighted are kept.

const SHEET_NAME = 'Sheet1'; // name of the tab to watch
const START_ROW = 2;         // first row to highlight (row 1 is the header)
// #ffd967 looks like Light Yellow 1 (#ffd966) but differs, so your own fills are kept
const HIGHLIGHT_COLOR = '#ffd967';

function onSelectionChange(e) {
  if (!e || !e.range) return;

  const sheet = e.source.getActiveSheet();
  if (sheet.getName() !== SHEET_NAME) return;

  const currentRow = e.range.getRow();
  const metaList = sheet.getDeveloperMetadata();
  let prevMeta = null;

  for (let i = 0; i < metaList.length; i++) {
    if (metaList[i].getKey() === 'rowHighlightState') {
      prevMeta = metaList[i];
      break;
    }
  }

  let prevState = null;
  if (prevMeta) {
    try {
      prevState = JSON.parse(prevMeta.getValue());
    } catch (err) {}
  }

  // Do nothing if clicking a different cell in the same row
  if (prevState && prevState.row === currentRow) return;

  // 1. Restore previous row's exact colors
  if (prevState && prevState.row && prevState.colors) {
    const cols = prevState.colors[0].length;
    const prevRange = sheet.getRange(prevState.row, 1, 1, cols);
    // Undo only cells that still have the highlight color; keep colors you applied yourself
    const restored = prevRange.getBackgrounds()[0].map((color, i) =>
      color === (prevState.color || '#efefef') ? prevState.colors[0][i] : color
    );
    prevRange.setBackgrounds([restored]);
  }

  // 2. Skip header row (row 1)
  if (currentRow < START_ROW) {
    if (prevMeta) prevMeta.remove();
    return;
  }

  // 3. Save current row's colors and apply the highlight color
  const maxCols = sheet.getMaxColumns();
  const currentRange = sheet.getRange(currentRow, 1, 1, maxCols);
  const stateJson = JSON.stringify({
    row: currentRow,
    color: HIGHLIGHT_COLOR,
    colors: currentRange.getBackgrounds()
  });

  if (prevMeta) {
    prevMeta.setValue(stateJson);
  } else {
    sheet.addDeveloperMetadata('rowHighlightState', stateJson);
  }

  currentRange.setBackground(HIGHLIGHT_COLOR);
}
