// ============================================================
// SCHOOL QR ATTENDANCE SYSTEM v2 — Google Apps Script
// Deploy: Web App → Execute as: Me → Who has access: Anyone
// ============================================================

const SPREADSHEET_ID = 'YOUR_SPREADSHEET_ID_HERE'; // ← REPLACE THIS
const STUDENTS_SHEET = 'STUDENTS';
const MASTER_SHEET   = 'ATTENDANCE_MASTER';

// ── TEACHER DIRECTORY ────────────────────────────────────────
// Edit this list to add your real teachers.
// Each teacher needs: name, phone, grade, section
// Students will see only teachers matching their chosen grade.
const TEACHERS = [
  // GRADE 7
  { name: 'Ms. Ana Reyes',       phone: '+63 917 100 0001', grade: 7,  section: 'Rizal'      },
  { name: 'Mr. Carlo Santos',    phone: '+63 917 100 0002', grade: 7,  section: 'Bonifacio'   },
  { name: 'Ms. Lorna Bautista',  phone: '+63 917 100 0003', grade: 7,  section: 'Mabini'      },
  { name: 'Mr. Jose Reyes',      phone: '+63 917 100 0004', grade: 7,  section: 'Luna'        },

  // GRADE 8
  { name: 'Ms. Maria Cruz',      phone: '+63 917 100 0005', grade: 8,  section: 'Sampaguita'  },
  { name: 'Mr. Pedro Lim',       phone: '+63 917 100 0006', grade: 8,  section: 'Rosal'       },
  { name: 'Ms. Elena Gomez',     phone: '+63 917 100 0007', grade: 8,  section: 'Adelfa'      },
  { name: 'Mr. Ramon Torres',    phone: '+63 917 100 0008', grade: 8,  section: 'Dahlia'      },

  // GRADE 9
  { name: 'Ms. Patricia Vega',   phone: '+63 917 100 0009', grade: 9,  section: 'Magiting'    },
  { name: 'Mr. Antonio Flores',  phone: '+63 917 100 0010', grade: 9,  section: 'Makatao'     },
  { name: 'Ms. Gloria Mendoza',  phone: '+63 917 100 0011', grade: 9,  section: 'Malinaw'     },

  // GRADE 10
  { name: 'Mr. Roberto Aquino',  phone: '+63 917 100 0012', grade: 10, section: 'Narra'       },
  { name: 'Ms. Cecilia Ramos',   phone: '+63 917 100 0013', grade: 10, section: 'Molave'      },
  { name: 'Mr. Eduardo Tan',     phone: '+63 917 100 0014', grade: 10, section: 'Yakal'       },

  // GRADE 11
  { name: 'Ms. Josephine Sy',    phone: '+63 917 100 0015', grade: 11, section: 'STEM-A'      },
  { name: 'Mr. Fernando Uy',     phone: '+63 917 100 0016', grade: 11, section: 'STEM-B'      },
  { name: 'Ms. Rowena Chua',     phone: '+63 917 100 0017', grade: 11, section: 'ABM-A'       },
  { name: 'Mr. Dennis Tan',      phone: '+63 917 100 0018', grade: 11, section: 'HUMSS-A'     },

  // GRADE 12
  { name: 'Ms. Marilou Ong',     phone: '+63 917 100 0019', grade: 12, section: 'STEM-A'      },
  { name: 'Mr. Benjamin Go',     phone: '+63 917 100 0020', grade: 12, section: 'STEM-B'      },
  { name: 'Ms. Teresita Lao',    phone: '+63 917 100 0021', grade: 12, section: 'ABM-A'       },
  { name: 'Mr. Alfredo King',    phone: '+63 917 100 0022', grade: 12, section: 'HUMSS-A'     },
];

// ── Utilities ────────────────────────────────────────────────
function getOrCreateSheet(name) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    // Add attendance header to new teacher sheet
    sheet.getRange(1, 1, 1, 9).setValues([[
      'Date', 'Time', 'Student ID', 'Full Name', 'LRN',
      'Grade Level', 'Section', 'Teacher Name', 'Student Phone'
    ]]);
    sheet.getRange(1, 1, 1, 9)
      .setBackground('#0f9d58').setFontColor('#fff').setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getSheet(name) {
  return SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(name);
}

function generateStudentID() {
  const sheet = getSheet(STUDENTS_SHEET);
  const lastRow = Math.max(sheet.getLastRow(), 1);
  const year = new Date().getFullYear().toString().slice(-2);
  return 'STU-' + year + '-' + String(lastRow).padStart(4, '0');
}

function now() {
  const d = new Date();
  const tz = Session.getScriptTimeZone();
  return {
    date: Utilities.formatDate(d, tz, 'yyyy-MM-dd'),
    time: Utilities.formatDate(d, tz, 'HH:mm:ss')
  };
}

// ── Sanitize sheet name (no special chars) ───────────────────
function safeSheetName(teacherName) {
  // Sheet name: "ATT_Ms_Ana_Reyes" style, max 100 chars
  return ('ATT_' + teacherName.replace(/[^a-zA-Z0-9 ]/g, '').replace(/\s+/g, '_')).slice(0, 100);
}

// ── Router ───────────────────────────────────────────────────
function doGet(e) {
  const action = e.parameter.action;
  let result;
  try {
    switch (action) {
      case 'getTeachers':    result = getTeachers(parseInt(e.parameter.grade)); break;
      case 'getStudent':     result = getStudent(e.parameter.studentId); break;
      case 'getAllStudents': result = getAllStudents(); break;
      case 'getAttendance':  result = getAttendance(e.parameter.teacherName, e.parameter.date); break;
      case 'checkDuplicate': result = checkDuplicate(e.parameter.studentId); break;
      default: result = { success: false, message: 'Unknown action: ' + action };
    }
  } catch(err) {
    result = { success: false, message: err.toString() };
  }
  return ContentService.createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const data = JSON.parse(e.postData.contents);
  let result;
  try {
    switch (data.action) {
      case 'registerStudent': result = registerStudent(data); break;
      case 'recordAttendance': result = recordAttendance(data); break;
      default: result = { success: false, message: 'Unknown action' };
    }
  } catch(err) {
    result = { success: false, message: err.toString() };
  }
  return ContentService.createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

// ── Teacher Functions ─────────────────────────────────────────
function getTeachers(grade) {
  const filtered = TEACHERS
    .filter(t => !grade || t.grade === grade)
    .map(t => ({ name: t.name, phone: t.phone, grade: t.grade, section: t.section }));
  return { success: true, teachers: filtered };
}

// ── Student Functions ─────────────────────────────────────────
function registerStudent(data) {
  const sheet = getSheet(STUDENTS_SHEET);
  const studentId = generateStudentID();

  // Find teacher info
  const teacher = TEACHERS.find(t => t.name === data.teacherName);
  const teacherPhone = teacher ? teacher.phone : data.teacherPhone || '';

  const qrData = JSON.stringify({
    id: studentId,
    name: data.fullName,
    lrn: data.lrn,
    grade: data.gradeLevel,
    section: data.section,
    teacher: data.teacherName
  });

  sheet.appendRow([
    studentId, data.fullName, data.lrn,
    data.gradeLevel, data.section,
    data.teacherName, teacherPhone,
    data.studentPhone || '', qrData
  ]);

  // Ensure teacher's own sheet exists
  getOrCreateSheet(safeSheetName(data.teacherName));

  return {
    success: true,
    studentId, qrData,
    teacherPhone,
    section: data.section,
    message: 'Student registered'
  };
}

function getStudent(studentId) {
  const sheet = getSheet(STUDENTS_SHEET);
  if (!sheet) return { success: false, message: 'STUDENTS sheet not found' };
  const data = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === studentId) {
      return {
        success: true,
        student: {
          studentId:    data[i][0],
          fullName:     data[i][1],
          lrn:          data[i][2],
          gradeLevel:   data[i][3],
          section:      data[i][4],
          teacherName:  data[i][5],
          teacherPhone: data[i][6],
          studentPhone: data[i][7]
        }
      };
    }
  }
  return { success: false, message: 'Student not found' };
}

function getAllStudents() {
  const sheet = getSheet(STUDENTS_SHEET);
  if (!sheet) return { success: true, students: [] };
  const data = sheet.getDataRange().getValues();
  const students = [];
  for (let i = 1; i < data.length; i++) {
    if (data[i][0]) students.push({
      studentId:    data[i][0],
      fullName:     data[i][1],
      lrn:          data[i][2],
      gradeLevel:   data[i][3],
      section:      data[i][4],
      teacherName:  data[i][5],
      teacherPhone: data[i][6],
      studentPhone: data[i][7]
    });
  }
  return { success: true, students };
}

// ── Attendance Functions ─────────────────────────────────────
function checkDuplicate(studentId) {
  const sheet = getSheet(MASTER_SHEET);
  if (!sheet) return { isDuplicate: false };
  const data = sheet.getDataRange().getValues();
  const fiveMinsAgo = new Date(Date.now() - 5 * 60 * 1000);
  const todayStr = now().date;

  for (let i = data.length - 1; i >= 1; i--) {
    if (data[i][2] === studentId && data[i][0] === todayStr) {
      const timeParts = (data[i][1] || '').split(':');
      if (timeParts.length === 3) {
        const rec = new Date();
        rec.setHours(+timeParts[0], +timeParts[1], +timeParts[2], 0);
        if (rec > fiveMinsAgo) return { isDuplicate: true, lastScan: data[i][1] };
      }
    }
  }
  return { isDuplicate: false };
}

function recordAttendance(data) {
  const dup = checkDuplicate(data.studentId);
  if (dup.isDuplicate) {
    return { success: false, duplicate: true, message: 'Already scanned at ' + dup.lastScan };
  }

  const ts = now();
  const row = [
    ts.date, ts.time,
    data.studentId, data.fullName, data.lrn,
    data.gradeLevel, data.section,
    data.teacherName, data.studentPhone || ''
  ];

  // 1. Write to MASTER attendance sheet
  const master = getOrCreateSheet(MASTER_SHEET);
  if (master.getLastRow() === 0 || (master.getLastRow() === 1 && master.getRange(1,1).getValue() === '')) {
    master.getRange(1, 1, 1, 9).setValues([[
      'Date','Time','Student ID','Full Name','LRN',
      'Grade Level','Section','Teacher Name','Student Phone'
    ]]);
    master.getRange(1,1,1,9).setBackground('#1a73e8').setFontColor('#fff').setFontWeight('bold');
    master.setFrozenRows(1);
  }
  master.appendRow(row);

  // 2. Write to teacher's own sheet
  const teacherSheet = getOrCreateSheet(safeSheetName(data.teacherName));
  teacherSheet.appendRow(row);

  return { success: true, date: ts.date, time: ts.time, message: 'Attendance recorded' };
}

function getAttendance(teacherName, date) {
  const sheetName = teacherName ? safeSheetName(teacherName) : MASTER_SHEET;
  const sheet = getSheet(sheetName);
  if (!sheet) return { success: true, records: [] };

  const data = sheet.getDataRange().getValues();
  const filterDate = date || now().date;
  const records = [];

  for (let i = 1; i < data.length; i++) {
    if (!date || data[i][0] === filterDate) {
      records.push({
        date: data[i][0], time: data[i][1],
        studentId: data[i][2], fullName: data[i][3], lrn: data[i][4],
        gradeLevel: data[i][5], section: data[i][6],
        teacherName: data[i][7], studentPhone: data[i][8]
      });
    }
  }
  return { success: true, records };
}

// ── ONE-TIME SETUP ────────────────────────────────────────────
function setupSheets() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);

  // STUDENTS
  let s = ss.getSheetByName(STUDENTS_SHEET) || ss.insertSheet(STUDENTS_SHEET);
  s.clearContents();
  s.getRange(1,1,1,9).setValues([[
    'Student ID','Full Name','LRN','Grade Level','Section',
    'Teacher Name','Teacher Phone','Student Phone','QR Code Data'
  ]]);
  s.getRange(1,1,1,9).setBackground('#1a73e8').setFontColor('#fff').setFontWeight('bold');
  s.setFrozenRows(1);

  // MASTER ATTENDANCE
  let m = ss.getSheetByName(MASTER_SHEET) || ss.insertSheet(MASTER_SHEET);
  m.clearContents();
  m.getRange(1,1,1,9).setValues([[
    'Date','Time','Student ID','Full Name','LRN',
    'Grade Level','Section','Teacher Name','Student Phone'
  ]]);
  m.getRange(1,1,1,9).setBackground('#0f9d58').setFontColor('#fff').setFontWeight('bold');
  m.setFrozenRows(1);

  // Create a sheet for EACH teacher
  TEACHERS.forEach(t => {
    getOrCreateSheet(safeSheetName(t.name));
  });

  Logger.log('✅ Setup complete! Created sheets for ' + TEACHERS.length + ' teachers.');
}
