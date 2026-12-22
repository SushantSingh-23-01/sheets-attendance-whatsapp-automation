function publishAttendance() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const timeZone = ss.getSpreadsheetTimeZone();
  const todayStr = Utilities.formatDate(new Date(), timeZone, CONFIG.DATE_FORMAT);

  // 1. Read spreadsheet data
  const studentsData = getStudentsData(ss);
  const formResponses = getFormResponses(ss);

  // 2. Generate messages for all configured Grades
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
  const outputSheet = ss.getSheetByName(CONFIG.SHEETS.OUTPUT);
  if (!outputSheet) throw new Error(`Missing sheet: ${CONFIG.SHEETS.OUTPUT}`);

  outputSheet
    .getRange(CONFIG.OUTPUT_RANGE)
    .setValues([messages]);

}

// --- Data Fetching Helpers ---

function buildGradeReport( {grade, todayStr, timeZone, studentsData, formResponses} ) {
  // 1. Ensure there is some data received from Form
  if (formResponses.length === 0) {
    return 'No responses recorded yet.';
  }

  // 2. Get the latest row for grade
  const latestRow = getLatestRowForGrade(formResponses, grade);
  if (!latestRow) {
    return `No attendance logged for grade: ${grade}`;
  }

  // 3. Compare Today's Date with latest entry date
  const latestDateStr = Utilities.formatDate(new Date(latestRow[0]), timeZone, CONFIG.DATE_FORMAT);
  if (latestDateStr !== todayStr) {
    return `No match. Latest entry was on ${latestDateStr}`;
  }

  // 4. Get List of present and absent students
  const presentStudents = parsePresentStudents(latestRow[2]);
  const absentStudents = getAbsentStudents(studentsData, grade, presentStudents);

  return formatWhatsappMessage(grade, latestDateStr, presentStudents, absentStudents);
}

function getStudentsData(ss) {
  const studentsSheet = ss.getSheetByName(CONFIG.SHEETS.DATA)
  if (!studentsSheet) throw new Error(`Missing sheet: ${CONFIG.SHEETS.DATA}`);
  return studentsSheet
    .getRange('A1:B')
    .getValues()
    .slice(1)
    .filter(row => row[0] !== '' && row[1] !== '');   // Only filter filled data
}

function getFormResponses(ss) {
  const responsesSheet = ss.getSheetByName(CONFIG.SHEETS.RESPONSES)
  if (!responsesSheet) throw new Error(`Missing sheet: ${CONFIG.SHEETS.RESPONSES}`);
  return responsesSheet
    .getDataRange()
    .getValues()
    .slice(1)     // Skip Header Rows
    .filter(row => row[0] !== '')
    .map(row => [row[0], row[1], row[6]]);            // [Timestamp, Grade, Present Students]
}

// --- Core Logic Helpers ---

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
    .filter( ([name, grade]) => {
      const cleanName = String(name).trim();
      return String(grade).trim() === String(targetGrade).trim() && !presentStudents.includes(cleanName);
    })
    .map( ([name]) => String(name).trim() );        // Only return name
}

// --- Formatting Helpers ---

function formatWhatsappMessage(grade, dateStr, presentStudents, absentStudents) {
  return [
    `*ATTENDANCE*`,
    `Grade: ${grade}`,
    `Date: ${dateStr}`,
    ``,
    `*Present*`,
    formatStudentList(presentStudents),
    ``,
    `*Absent*`,
    formatStudentList(absentStudents),
  ].join('\n');
}

function formatStudentList(students) {
  if (students.length === 0) return 'None';
  return students.map( (name, i) => `${i + 1}. ${name}`).join('\n');
}
