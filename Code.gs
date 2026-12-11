// Highlights the selected row in Light Yellow 1 and restores its colors when you leave.
// Works on every tab, with nothing to configure. Colors you apply yourself are kept.

// #ffd967 looks like Light Yellow 1 (#ffd966) but differs, so your own fills are kept
const HIGHLIGHT_COLOR = '#ffd967';
const STATE_KEY = 'rowHighlightState';

function onSelectionChange(e) {
  if (!e || !e.range) return;

  const sheet = e.range.getSheet();
  const row = e.range.getRow();
  const meta = sheet.getDeveloperMetadata().find(m => m.getKey() === STATE_KEY);

  let prev = null;
  if (meta) {
    try {
      prev = JSON.parse(meta.getValue());
    } catch (err) {}
  }

  // Same row as before: nothing to do
  if (prev && prev.row === row) return;

  // Restore the previous row, keeping any color you applied yourself
  if (prev) {
    const range = sheet.getRange(prev.row, 1, 1, prev.colors[0].length);
    range.setBackgrounds([range.getBackgrounds()[0].map((color, i) =>
      color === HIGHLIGHT_COLOR ? prev.colors[0][i] : color
    )]);
  }

  // Frozen header rows are never highlighted
  if (row <= sheet.getFrozenRows()) {
    if (meta) meta.remove();
    return;
  }

  // Remember this row's colors, then highlight it
  const current = sheet.getRange(row, 1, 1, sheet.getMaxColumns());
  const state = JSON.stringify({ row: row, colors: current.getBackgrounds() });
  if (meta) {
    meta.setValue(state);
  } else {
    sheet.addDeveloperMetadata(STATE_KEY, state);
  }
  current.setBackground(HIGHLIGHT_COLOR);
}
