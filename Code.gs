/**
 * Finds the last non-empty column in a given row.
 * @param {Sheet} SheetName - The sheet to search.
 * @param {number} rowNo - The row number to check.
 * @returns {number} Last column with data.
 */
function findLastCol(SheetName, rowNo) {
  var LCol = SheetName.getLastColumn();
  var range = SheetName.getRange(rowNo, LCol);
  
  if (range.getValue() !== "") {    
    return LCol; // Last column has data
  } else {
    // Jump backward to the last non-empty cell
    LCol = range.getNextDataCell(SpreadsheetApp.Direction.PREVIOUS).getColumn();    
    return LCol;
  }    
}


function exportActiveData() {
  const sheet = SpreadsheetApp.getActiveSheet();
  const lastRow = sheet.getLastRow();
  const lastCol = findLastCol(sheet, 2); // Checks row 2 for column bounds
  
  const data = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  Logger.log(data); // Logs only relevant data (no empty columns!)
}
