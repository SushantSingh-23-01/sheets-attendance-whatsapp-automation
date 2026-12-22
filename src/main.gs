const CONFIG = {
  GRADES: [9, 10, 11, 12],
  OUTPUT_RANGE: 'B3:E3',
  SHEETS: {
    OUTPUT: 'Script Output',
    DATA: 'Data',
    RESPONSES: 'Form Responses All',
  },
  DATE_FORMAT: 'dd-MM-yyyy',
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Attendance Menu')
    .addItem('Generate Attendance', 'publishAttendance')
    .addToUi();
}

function publishAttendance() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const timeZone = ss.getSpreadsheetTimeZone();
  const todayStr = Utilities.formatDate(new Date(), timeZone, CONFIG.DATE_FORMAT);

  // 1. Read spreadsheet data
  const studentsData = getStudentsData(ss);
  const formResponses = getFormResponses(ss);

  // 2. Generate messages for all configured grades
  const messages = CONFIG.GRADES.map(grade =>
    buildGradeReport({
      grade,
      todayStr,
      timeZone,
      studentsData,
      formResponses,
    })
  );

  // 3. Write all results in one batch operation
  ss.getSheetByName(CONFIG.SHEETS.OUTPUT)
    .getRange(CONFIG.OUTPUT_RANGE)
    .setValues([messages]);
}

// --- Data Fetching Helpers ---

function getStudentsData(ss) {
  return ss
    .getSheetByName(CONFIG.SHEETS.DATA)
    .getRange('A1:B')
    .getValues()
    .filter(row => row[0] !== '' && row[1] !== '');
}

function getFormResponses(ss) {
  return ss
    .getSheetByName(CONFIG.SHEETS.RESPONSES)
    .getDataRange()
    .getValues()
    .slice(1) // Skip header row
    .filter(row => row[0] !== '')
    .map(row => [row[0], row[1], row[6]]); // [Timestamp, Grade, Present Students]
}

// --- Core Logic Helpers ---

function buildGradeReport({ grade, todayStr, timeZone, studentsData, formResponses }) {
  if (formResponses.length === 0) {
    return 'No responses recorded yet.';
  }

  const latestRow = getLatestRowForGrade(formResponses, grade);
  if (!latestRow) {
    return `No attendance logged for grade: ${grade}`;
  }

  const latestDateStr = Utilities.formatDate(new Date(latestRow[0]), timeZone, CONFIG.DATE_FORMAT);
  if (latestDateStr !== todayStr) {
    return `No match. Latest entry was on ${latestDateStr}`;
  }

  const presentStudents = parsePresentStudents(latestRow[2]);
  const absentStudents = getAbsentStudents(studentsData, grade, presentStudents);

  return formatWhatsappMsg(grade, latestDateStr, presentStudents, absentStudents);
}

function getLatestRowForGrade(rows, targetGrade) {
  const gradeRows = rows.filter(
    row => String(row[1]).trim() === String(targetGrade).trim() && row[0] instanceof Date
  );

  if (gradeRows.length === 0) return null;

  // Sort ascending (oldest to newest) and return the last entry
  gradeRows.sort((a, b) => a[0].getTime() - b[0].getTime());
  return gradeRows[gradeRows.length - 1];
}

function parsePresentStudents(rawValue) {
  const cleaned = String(rawValue || '').trim();
  return cleaned ? cleaned.split(/\s*,\s*/) : [];
}

function getAbsentStudents(studentsData, targetGrade, presentStudents) {
  return studentsData
    .filter(([name, grade]) => String(grade).trim() === String(targetGrade).trim() && !presentStudents.includes(name))
    .map(([name]) => name);
}

// --- Formatting Helpers ---

function formatWhatsappMsg(grade, dateStr, presentStudents, absentStudents) {
  return [
    `*ATTENDANCE*`,
    `Grade: ${grade}`,
    `Date: ${dateStr}`,
    ``,
    `*Present*:`,
    formatStudentList(presentStudents),
    ``,
    `*Absent*:`,
    formatStudentList(absentStudents),
  ].join('\n');
}

function formatStudentList(students) {
  if (students.length === 0) return 'None';
  return students.map((name, i) => `${i + 1}. ${name}`).join('\n');
}
