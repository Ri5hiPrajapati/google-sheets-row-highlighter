const PARENT_FOLDER_ID = "1Hx2iYLzMCfOu0S5G6n71Okc39o0tT2iq";
const SHEET_NAME = "online applied working on 30 04 2026";
const START_ROW = 2;
const NAME_COL = 3;  // Column C (Applicant Name)
const LINK_COL = 39; // Column AM (Google drive link)

// Runs automatically via an Installable "On edit" trigger
function handleOnEdit(e) {
  if (!e || !e.range) return;

  const sheet = e.range.getSheet();
  if (sheet.getName() !== SHEET_NAME) return;

  const startCol = e.range.getColumn();
  const endCol = e.range.getLastColumn();
  const startRow = Math.max(e.range.getRow(), START_ROW);
  const endRow = e.range.getLastRow();

  // Exit immediately if the edit did not touch Column C (rows 2+)
  if (startCol > NAME_COL || endCol < NAME_COL || endRow < START_ROW) return;

  const numRows = endRow - startRow + 1;
  const names = sheet.getRange(startRow, NAME_COL, numRows, 1).getValues();
  const links = sheet.getRange(startRow, LINK_COL, numRows, 1).getValues();

  // Build normalized folder lookup map
  const folderMap = getFolderMap_();

  for (let i = 0; i < numRows; i++) {
    const rawName = normalizeName_(names[i][0]);
    if (!rawName) {
      links[i][0] = ""; // Clear link if name was deleted
      continue;
    }

    if (folderMap[rawName]) {
      const matchedFolder = folderMap[rawName];
      try {
        matchedFolder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      } catch (err) {
        // Fallback if domain policy restricts public link sharing
      }
      links[i][0] = matchedFolder.getUrl();
    }
  }

  sheet.getRange(startRow, LINK_COL, numRows, 1).setValues(links);
}

// Bulk sync all rows manually from the menu
function syncDriveFolderLinks() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (!sheet) throw new Error("Tab not found: " + SHEET_NAME);

  const lastRow = sheet.getLastRow();
  if (lastRow < START_ROW) return;

  const numRows = lastRow - START_ROW + 1;
  const names = sheet.getRange(START_ROW, NAME_COL, numRows, 1).getValues();
  const links = sheet.getRange(START_ROW, LINK_COL, numRows, 1).getValues();
  const folderMap = getFolderMap_();

  for (let i = 0; i < numRows; i++) {
    const rawName = normalizeName_(names[i][0]);
    const existingLink = String(links[i][0] || "").trim();

    if (rawName && !existingLink && folderMap[rawName]) {
      const matchedFolder = folderMap[rawName];
      try {
        matchedFolder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      } catch (err) {}
      links[i][0] = matchedFolder.getUrl();
    }
  }

  sheet.getRange(START_ROW, LINK_COL, numRows, 1).setValues(links);
}

function getFolderMap_() {
  const parentFolder = DriveApp.getFolderById(PARENT_FOLDER_ID);
  const subFolders = parentFolder.getFolders();
  const map = {};
  while (subFolders.hasNext()) {
    const folder = subFolders.next();
    map[normalizeName_(folder.getName())] = folder;
  }
  return map;
}

function normalizeName_(val) {
  return String(val || "").trim().replace(/\s+/g, " ").toUpperCase();
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Drive Sync")
    .addItem("Sync All Folder Links to AM", "syncDriveFolderLinks")
    .addToUi();
}

// Highlight active row in Light Grey 1 (#efefef) and restore previous colors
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
    // Undo only cells that are still highlight grey; keep colors you applied yourself
    const restored = prevRange.getBackgrounds()[0].map((color, i) =>
      color === '#efefef' ? prevState.colors[0][i] : color
    );
    prevRange.setBackgrounds([restored]);
  }

  // 2. Skip header row (row 1)
  if (currentRow < START_ROW) {
    if (prevMeta) prevMeta.remove();
    return;
  }

  // 3. Save current row's colors and apply Light Grey 1 (#efefef)
  const maxCols = sheet.getMaxColumns();
  const currentRange = sheet.getRange(currentRow, 1, 1, maxCols);
  const stateJson = JSON.stringify({
    row: currentRow,
    colors: currentRange.getBackgrounds()
  });

  if (prevMeta) {
    prevMeta.setValue(stateJson);
  } else {
    sheet.addDeveloperMetadata('rowHighlightState', stateJson);
  }

  currentRange.setBackground('#efefef');
}
