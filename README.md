# Google Sheets Utilities 🚀  

A collection of **Google Apps Script** helpers to supercharge your Sheets automation.  

## 🔧 Functions  

### `findLastCol(sheet, rowNo)`  
Finds the last non-empty column in a given row, ignoring trailing blanks.  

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

<img width="905" height="418" alt="image" src="https://github.com/user-attachments/assets/964c0522-0d96-411c-8d88-4e4769dfe3e9" />


**##Imagine you have a sales report where some rows have trailing empty columns. You want to export only filled data without blanks.**


function exportActiveData() {
  const sheet = SpreadsheetApp.getActiveSheet();
  const lastRow = sheet.getLastRow();
  const lastCol = findLastCol(sheet, 2); // Checks row 2 for column bounds
  
  const data = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  Logger.log(data); // Logs only relevant data (no empty columns!)
  }

  <img width="900" height="206" alt="image" src="https://github.com/user-attachments/assets/0d00af9c-673a-4a7d-92ae-9974e8d9d68c" />


  🚀 Why Use This?
✅ Dynamic Data Handling – Works even if columns are added/removed.
✅ Prevents "No Data" Errors – Skips empty trailing columns.
✅ Efficient – Uses getNextDataCell() for fast traversal.
