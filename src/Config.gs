const CONFIG = {
  GRADES: [9, 10, 11, 12],
  OUTPUT_RANGE: 'B3:E3',
  SHEETS: {
    OUTPUT: 'Script Output',
    DATA: 'Raw Data',
    RESPONSES: 'Form Responses Main',
  },
  DATE_FORMAT: 'dd-MM-yyyy',
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Attendance Menu')
    .addItem('Generate Attendance', 'publishAttendance')
    .addToUi();
}
