// Core sheet names and constants used across the app.
const SHEET_NAMES = {
  teachers: '설정_강사정보',
  classes: '설정_반정보',
  students: '학생정보',
  attendance: '출석기록',
  payments: '납부기록'
};

const STATUS = ['출석', '결석', '보충', '휴강'];
const TIMEZONE = 'Asia/Seoul';

function doGet() {
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('오르마 통합 관리 시스템')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function login(id, pw) {
  if (!id || !pw) return fail('아이디와 비밀번호를 모두 입력하세요.');

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const teacherSheet = getSheetOrThrow(ss, SHEET_NAMES.teachers, "오류: '설정_강사정보' 시트가 없습니다. DB생성 스크립트를 먼저 실행하세요.");

  const rows = teacherSheet.getDataRange().getValues();
  const userRow = rows.slice(1).find(row => String(row[0]) === String(id) && String(row[1]) === String(pw));
  if (!userRow) return fail('아이디 또는 비밀번호가 틀렸습니다.');

  const name = userRow[2];
  const assigned = String(userRow[3] || '').trim();
  const role = (assigned.toUpperCase() === 'ALL' || String(id) === 'master') ? 'director' : 'teacher';

  const classSheet = getSheetOrThrow(ss, SHEET_NAMES.classes, "오류: '설정_반정보' 시트가 없습니다.");
  const classMap = buildClassBranchMap(classSheet);

  let structure = {};
  if (role === 'teacher') {
    structure = buildTeacherStructure(assigned, classMap);
  }

  return { success: true, name, role, structure };
}

function getStudentList(branch, className, date) {
  if (!branch || !className || !date) return [];
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const studentSheet = getSheetOrThrow(ss, SHEET_NAMES.students, '학생정보 시트를 찾을 수 없습니다.');
  const recordSheet = ss.getSheetByName(SHEET_NAMES.attendance);

  const studentRows = studentSheet.getDataRange().getValues();
  const students = studentRows.slice(1)
    .filter(row => row[0] === branch && row[5] === className && row[7] === '재원')
    .map(row => ({
      id: row[1],
      name: row[2],
      school: row[4],
      status: STATUS[0]
    }));

  if (!recordSheet || recordSheet.getLastRow() <= 1) return students;

  const targetDate = normalizeDateString(date);
  const records = recordSheet.getDataRange().getValues();
  const recordMap = {};
  records.slice(1).forEach(row => {
    const rowDate = normalizeDateString(row[0]);
    if (rowDate === targetDate && row[4] === className) {
      recordMap[row[2]] = row[5];
    }
  });

  return students.map(s => ({ ...s, status: recordMap[s.id] || s.status }));
}

function saveAttendance(submitData) {
  const required = ['date', 'branch', 'className', 'teacher'];
  if (!submitData || required.some(k => !submitData[k])) return fail('필수 입력이 누락되었습니다.');
  if (!Array.isArray(submitData.students) || submitData.students.length === 0) return fail('저장할 학생이 없습니다.');

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getSheetOrThrow(ss, SHEET_NAMES.attendance, '출석기록 시트를 찾을 수 없습니다.');

  const targetDate = normalizeDateString(submitData.date);
  const data = sheet.getDataRange().getValues();
  const header = data[0] || ['날짜', '지점', '학생ID', '학생명', '반이름', '상태', '강사명', '비고'];

  const filtered = data.slice(1).filter(row => {
    const rowDate = normalizeDateString(row[0]);
    return !(rowDate === targetDate && row[4] === submitData.className);
  });

  const newRows = submitData.students.map(student => ([
    targetDate,
    submitData.branch,
    student.id,
    student.name,
    submitData.className,
    STATUS.includes(student.status) ? student.status : STATUS[0],
    submitData.teacher,
    ''
  ]));

  sheet.clearContents();
  const next = [header, ...filtered, ...newRows];
  sheet.getRange(1, 1, next.length, next[0].length).setValues(next);
  return { success: true, count: newRows.length };
}

function getAttendanceHistory(teacherName, months) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.attendance);
  if (!sheet || sheet.getLastRow() <= 1) return { success: true, data: [] };

  const rows = sheet.getDataRange().getValues().slice(1);
  const cutoff = months ? subtractMonths(new Date(), months) : new Date(0);

  const history = rows
    .filter(row => {
      const rowDate = asDate(row[0]);
      return rowDate && rowDate >= cutoff;
    })
    .filter(row => !teacherName || row[6] === teacherName)
    .map(row => ({
      date: normalizeDateString(row[0]),
      name: row[3],
      className: row[4],
      status: row[5]
    }))
    .sort((a, b) => new Date(b.date) - new Date(a.date));

  return { success: true, data: history };
}

function getDirectorData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const studentSheet = getSheetOrThrow(ss, SHEET_NAMES.students, '학생정보 시트를 찾을 수 없습니다.');
  const classSheet = getSheetOrThrow(ss, SHEET_NAMES.classes, '반정보 시트를 찾을 수 없습니다.');
  const recordSheet = ss.getSheetByName(SHEET_NAMES.attendance);

  const classInfos = {};
  const classData = classSheet.getDataRange().getValues();
  classData.slice(1).forEach(row => { classInfos[row[1]] = row[2] ? Number(row[2]) : 0; });

  const attendanceData = recordSheet ? recordSheet.getDataRange().getValues().slice(1) : [];
  const studentAttendanceMap = {};
  const instructorSalaryMap = {};

  const now = new Date();
  attendanceData.forEach(row => {
    const status = row[5];
    const teacher = row[6];
    const className = row[4];
    const studentId = row[2];
    const rowDate = asDate(row[0]);

    if (!studentAttendanceMap[studentId]) studentAttendanceMap[studentId] = [];
    if (studentAttendanceMap[studentId].length < 4) studentAttendanceMap[studentId].push(status);

    if (rowDate && rowDate.getMonth() === now.getMonth() && rowDate.getFullYear() === now.getFullYear()) {
      if (['출석', '보충', '영상'].includes(status)) {
        if (!instructorSalaryMap[teacher]) instructorSalaryMap[teacher] = { count: 0, amount: 0 };
        instructorSalaryMap[teacher].count++;
        instructorSalaryMap[teacher].amount += (classInfos[className] || 0) / 8;
      }
    }
  });

  const studentsData = studentSheet.getDataRange().getValues();
  const students = studentsData.slice(1)
    .filter(row => row[7] === '재원')
    .map(row => buildStudentDashboardRow(row, classInfos, studentAttendanceMap));

  const salaries = Object.keys(instructorSalaryMap).map(name => ({
    name,
    count: instructorSalaryMap[name].count,
    amount: Math.floor(instructorSalaryMap[name].amount)
  }));

  return { success: true, students, salaries };
}

function registerPayment(studentId, payDate, amount, method) {
  if (!studentId || !payDate) return fail('학생 정보 또는 납부일이 누락되었습니다.');
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const studentSheet = getSheetOrThrow(ss, SHEET_NAMES.students, '학생정보 시트를 찾을 수 없습니다.');
  const paySheet = ss.getSheetByName(SHEET_NAMES.payments);

  const data = studentSheet.getDataRange().getValues();
  let studentRowIndex = -1;
  let studentName = '';

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][1]) === String(studentId)) {
      studentRowIndex = i + 1; // 1-based
      studentName = data[i][2];
      break;
    }
  }

  if (studentRowIndex === -1) return fail('학생을 찾을 수 없습니다.');

  const dueCell = studentSheet.getRange(studentRowIndex, 9);
  const currentDue = asDate(dueCell.getValue()) || asDate(payDate) || new Date();
  const newDueDate = new Date(currentDue.getTime());
  newDueDate.setDate(newDueDate.getDate() + 28);

  dueCell.setValue(newDueDate);
  studentSheet.getRange(studentRowIndex, 10).setValue('대기');

  if (paySheet) {
    paySheet.appendRow([
      `PAY_${new Date().getTime()}`,
      asDate(payDate),
      '',
      studentId,
      studentName,
      amount,
      method || '미지정',
      '', '', '', '납부완료'
    ]);
  }

  return { success: true };
}

function getSheetOrThrow(ss, name, message) {
  const sheet = ss.getSheetByName(name);
  if (!sheet) throw new Error(message || `${name} 시트를 찾을 수 없습니다.`);
  return sheet;
}

function buildClassBranchMap(classSheet) {
  const lastRow = classSheet.getLastRow();
  if (lastRow < 2) return {};

  const data = classSheet.getRange(2, 1, lastRow - 1, 3).getValues();
  const map = {};
  data.forEach(row => { if (row[0] && row[1]) map[row[1]] = row[0]; });
  return map;
}

function buildTeacherStructure(assigned, classMap) {
  const structure = {};
  const classes = assigned.split(',').map(s => s.trim()).filter(Boolean);
  classes.forEach(cls => {
    const branch = classMap[cls];
    if (!branch) return;
    if (!structure[branch]) structure[branch] = [];
    structure[branch].push(cls);
  });
  return structure;
}

function normalizeDateString(value) {
  if (!value) return '';
  if (value instanceof Date) return Utilities.formatDate(value, TIMEZONE, 'yyyy-MM-dd');
  return String(value).slice(0, 10);
}

function asDate(value) {
  if (!value) return null;
  if (value instanceof Date) return value;
  const parsed = new Date(value);
  return isNaN(parsed.getTime()) ? null : parsed;
}

function subtractMonths(date, months) {
  const d = new Date(date.getTime());
  d.setMonth(d.getMonth() - months);
  return d;
}

function buildStudentDashboardRow(row, classInfos, attendanceMap) {
  const studentId = row[1];
  const className = row[5];
  const tuition = classInfos[className] || 0;

  const dueDate = asDate(row[8]);
  const dueDateStr = dueDate ? Utilities.formatDate(dueDate, TIMEZONE, 'yyyy-MM-dd') : '-';
  const today = new Date(); today.setHours(0, 0, 0, 0);
  const due = dueDate ? new Date(dueDate.getFullYear(), dueDate.getMonth(), dueDate.getDate()) : null;
  const dDay = due ? Math.floor((due - today) / (1000 * 60 * 60 * 24)) : 999;

  return {
    id: studentId,
    name: row[2],
    branch: row[0],
    className,
    tuition,
    dueDate: dueDateStr,
    lastPayDate: '-',
    dDay,
    recentAtt: attendanceMap[studentId] || []
  };
}

function fail(message) {
  return { success: false, message };
}
