//열너비, 줄바꿈은 gui 로 합니다




function prepareRows() {
  const sheet = SpreadsheetApp.getActiveSheet();

  const targetRows = 1000; // 원하는 총 행 수
  const currentRows = sheet.getMaxRows();

  if (currentRows < targetRows) {
    sheet.insertRowsAfter(currentRows, targetRows - currentRows);
  }

  sheet.setRowHeights(2, targetRows - 1, 60);
}


function setRowHeight() {
  const sheet = SpreadsheetApp.getActiveSheet();
  const totalRows = sheet.getMaxRows();

  sheet.setRowHeights(2, totalRows - 1, 60);
}
