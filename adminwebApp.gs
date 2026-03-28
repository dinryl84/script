// ============================================================
// BNHS GRADE PORTAL — ADMIN WEB APP
// Version: 1.0
// Deployed from: Central Accounts Sheet — Apps Script
// Deploy as: Web App — Execute as Me — Anyone with access
//
// This is a SEPARATE deployment from the Central API.
// The Central API handles student login/password.
// This Admin Web App handles all admin setup tasks.
//
// HOW TO DEPLOY:
// 1. Open Central Accounts Sheet → Extensions → Apps Script
// 2. Create a new file: click + → Script → name it "AdminWebApp"
// 3. Paste this entire script into that file
// 4. Click Deploy → New deployment
//    - Type: Web App
//    - Execute as: Me
//    - Who has access: Anyone (PIN protects it on the frontend)
// 5. Copy the /exec URL — this is your Admin Portal URL
// ============================================================

// ── Constants ─────────────────────────────────────────────────
const ADMIN_SALT         = 'admin_bnhs';
const ADMIN_PIN_HASH     = '0104469f83c0b8c4e0f099357629db331d3ab6a8d470ef8046e973bfae3fd272';
const PORTAL_SALT        = 'baganga_nhs_2025';
const CENTRAL_SHEET_NAME = 'Accounts';

// JHS Subjects (Grade 7-10)
const JHS_SUBJECTS = [
  { name: 'Mathematics',                          prefix: 'Math'      },
  { name: 'Science',                              prefix: 'Science'   },
  { name: 'English',                              prefix: 'English'   },
  { name: 'Filipino',                             prefix: 'Filipino'  },
  { name: 'Araling Panlipunan',                   prefix: 'AP'        },
  { name: 'Edukasyon sa Pagpapakatao',             prefix: 'EsP'       },
  { name: 'Technology and Livelihood Education',   prefix: 'TLE'       },
  { name: 'Music and Arts',                        prefix: 'MusicArts' },
  { name: 'PE and Health',                         prefix: 'PEHealth'  },
];

// Section registry
const SECTION_REGISTRY = {
  7:  ['Courage', 'Piety'],
  8:  ['Agila', 'Kalapati'],
  9:  ['Jacinto', 'Malvar'],
  10: ['Baltazar', 'Bonifacio'],
  11: ['Unity', 'Valor'],
  12: ['Duterte', 'Marcos'],
};

// ── Web App entry points ──────────────────────────────────────
function doGet(e) {
  return HtmlService
    .createHtmlOutputFromFile('AdminUI')
    .setTitle('Admin Portal — BNHS Grade Portal')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  const params = JSON.parse(e.postData.contents);
  const action = params.action || '';

  // Verify PIN on every request
  if (!verifyPin(params.pin || '')) {
    return jsonResponse({ success: false, error: 'Invalid PIN.' });
  }

  try {
    if (action === 'getSections')    return jsonResponse(getSections());
    if (action === 'getTeachers')    return jsonResponse(getTeachers());
    if (action === 'saveTeacher')    return jsonResponse(saveTeacher(params));
    if (action === 'deleteTeacher')  return jsonResponse(deleteTeacher(params));
    if (action === 'importStudents') return jsonResponse(importStudents(params));
    if (action === 'getConfigBlock') return jsonResponse(getConfigBlock(params));
    return jsonResponse({ success: false, error: 'Unknown action.' });
  } catch (err) {
    return jsonResponse({ success: false, error: err.message });
  }
}

// ── PIN verification ──────────────────────────────────────────
function verifyPin(pin) {
  const hash = sha256(pin + ADMIN_SALT);
  return hash === ADMIN_PIN_HASH;
}

// ── getSections ───────────────────────────────────────────────
function getSections() {
  // Also read any custom sections from the Registry sheet
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let customSections = {};

  try {
    const regSheet = ss.getSheetByName('SectionRegistry');
    if (regSheet) {
      const data = regSheet.getDataRange().getValues();
      for (let i = 1; i < data.length; i++) {
        const grade   = parseInt(data[i][0]);
        const section = String(data[i][1]).trim();
        if (grade && section) {
          if (!customSections[grade]) customSections[grade] = [];
          customSections[grade].push(section);
        }
      }
    }
  } catch (_) {}

  // Merge defaults with custom
  const merged = {};
  for (const grade of Object.keys(SECTION_REGISTRY)) {
    merged[grade] = [...SECTION_REGISTRY[grade]];
  }
  for (const grade of Object.keys(customSections)) {
    if (!merged[grade]) merged[grade] = [];
    for (const s of customSections[grade]) {
      if (!merged[grade].includes(s)) merged[grade].push(s);
    }
  }

  return { success: true, sections: merged, subjects: JHS_SUBJECTS };
}

// ── Teacher management ────────────────────────────────────────
function getTeachers() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('Teachers');
  if (!sheet) return { success: true, teachers: [] };

  const data     = sheet.getDataRange().getValues();
  const teachers = [];
  for (let i = 1; i < data.length; i++) {
    const id   = String(data[i][0]).trim();
    const name = String(data[i][1]).trim();
    const url  = String(data[i][2]).trim();
    const ssId = String(data[i][3]).trim();
    if (name) teachers.push({ id, name, url, ssId });
  }
  return { success: true, teachers };
}

function saveTeacher(params) {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  let sheet   = ss.getSheetByName('Teachers');

  if (!sheet) {
    sheet = ss.insertSheet('Teachers');
    sheet.appendRow(['ID', 'Name', 'Subject API URL', 'Spreadsheet ID', 'Date Added']);
    sheet.setFrozenRows(1);
  }

  const name  = String(params.name || '').trim();
  const TEMPLATE_URL = 'https://script.google.com/macros/s/AKfycbwdYC-DZR36LW1t3sXeN55MGYrUNiOIyP-ey8frG-q_8wv-Br0c7Ey6jLvxbucgE645kg/exec';
const url  = String(params.url  || '').trim() || TEMPLATE_URL;
  const ssId  = String(params.ssId || '').trim();

  if (!name) return { success: false, error: 'Teacher name is required.' };

  // Check if updating existing
  const id = params.id || Utilities.getUuid();
  const data = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === id) {
      sheet.getRange(i + 1, 2).setValue(name);
      sheet.getRange(i + 1, 3).setValue(url);
      sheet.getRange(i + 1, 4).setValue(ssId);
      return { success: true, message: 'Teacher updated.', id };
    }
  }

  // New teacher
  sheet.appendRow([id, name, url, ssId, new Date()]);
  return { success: true, message: 'Teacher added.', id };
}

function deleteTeacher(params) {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Teachers');
  if (!sheet) return { success: false, error: 'Teachers sheet not found.' };

  const id   = String(params.id || '').trim();
  const data = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === id) {
      sheet.deleteRow(i + 1);
      return { success: true, message: 'Teacher deleted.' };
    }
  }
  return { success: false, error: 'Teacher not found.' };
}

// ── importStudents ────────────────────────────────────────────
// params: { grade, section, subjects: [{name, prefix, teacherId}], students: [{lrn, name}] }
function importStudents(params) {
  const grade    = parseInt(params.grade);
  const section  = String(params.section).trim();
  const subjects = params.subjects || [];
  const students = params.students || [];
  const results  = [];

  if (!grade || !section) return { success: false, error: 'Grade and section are required.' };
  if (students.length === 0) return { success: false, error: 'No students to import.' };

  const ss         = SpreadsheetApp.getActiveSpreadsheet();
  const sectionKey = `Grade ${grade}-${section}`;

  // ── 1. Get teachers ────────────────────────────────────────
  const teachersData = getTeachers().teachers;
  const teacherMap   = {};
  for (const t of teachersData) teacherMap[t.id] = t;

  // ── 2. Group subjects by teacher ───────────────────────────
  const teacherSubjects = {};
  for (const subj of subjects) {
    if (!subj.teacherId) continue;
    if (!teacherSubjects[subj.teacherId]) teacherSubjects[subj.teacherId] = [];
    teacherSubjects[subj.teacherId].push(subj);
  }

  // ── 3. For each teacher — create/update their spreadsheet ──
  for (const teacherId of Object.keys(teacherSubjects)) {
    const teacher = teacherMap[teacherId];
    if (!teacher) continue;

    const subjList = teacherSubjects[teacherId];
    let teacherSS;

    // Get or create teacher spreadsheet
    if (teacher.ssId) {
      try {
        teacherSS = SpreadsheetApp.openById(teacher.ssId);
      } catch (_) {
        teacherSS = null;
      }
    }

    if (!teacherSS) {
      // Copy from template instead of creating blank
      const TEMPLATE_ID = '1trLCydGswlnO4H-Qkt0XqE_-Or7uqNanEBqHVG-jzhU';
      const TEMPLATE_API_URL = 'https://script.google.com/macros/s/AKfycbwdYC-DZR36LW1t3sXeN55MGYrUNiOIyP-ey8frG-q_8wv-Br0c7Ey6jLvxbucgE645kg/exec';

      // Copy template spreadsheet
      const templateFile = DriveApp.getFileById(TEMPLATE_ID);
      const copiedFile   = templateFile.makeCopy(`BNHS Grade Portal — ${teacher.name}`);
      const newId        = copiedFile.getId();
      teacherSS          = SpreadsheetApp.openById(newId);

      // Update teacher record — use template API URL as default
      saveTeacher({ pin: params.pin, id: teacherId, name: teacher.name, url: TEMPLATE_API_URL, ssId: newId });
      teacher.ssId = newId;
      teacher.url  = TEMPLATE_API_URL;

      results.push({ type: 'info', message: `Created spreadsheet for ${teacher.name} (copied from template)` });
      results.push({ type: 'info', message: `⚠️ Open the new spreadsheet → Apps Script → Deploy as Web App → paste the URL back into Teacher record` });
    }
    // ── 4. For each subject — create/update tab ────────────
    for (const subj of subjList) {
      const tabName = `${subj.prefix}-Grade${grade}-${section}`;
      let tabSheet  = teacherSS.getSheetByName(tabName);

      if (!tabSheet) {
        tabSheet = teacherSS.insertSheet(tabName);
        tabSheet.appendRow(['LRN', 'Full name', 'Q1', 'Q2', 'Q3', 'Q4']);
        tabSheet.setFrozenRows(1);

        // Format header row
        tabSheet.getRange(1, 1, 1, 6).setFontWeight('bold');
        tabSheet.setColumnWidth(1, 140);
        tabSheet.setColumnWidth(2, 220);

        results.push({ type: 'info', message: `Created tab: ${tabName}` });
      }

      // ── 5. Paste students into tab ─────────────────────
      const existing    = tabSheet.getDataRange().getValues();
      const existingLRN = new Set(existing.slice(1).map(r => String(r[0]).trim()));

      let added = 0;
      for (const student of students) {
        if (existingLRN.has(student.lrn)) continue;
        tabSheet.appendRow([student.lrn, student.name, '', '', '', '']);
        existingLRN.add(student.lrn);
        added++;
      }

      results.push({
        type:    'success',
        message: `${tabName}: ${added} student(s) added${added < students.length ? `, ${students.length - added} already existed` : ''}`
      });
    }

    // Share with teacher if email provided
    if (teacher.email) {
      try {
        teacherSS.addEditor(teacher.email);
        results.push({ type: 'info', message: `Shared with ${teacher.email}` });
      } catch (_) {}
    }
  }

  // ── 6. Update Central Accounts Sheet ──────────────────────
  const accountsSheet = ss.getSheetByName(CENTRAL_SHEET_NAME);
  if (!accountsSheet) {
    results.push({ type: 'error', message: 'Central Accounts Sheet not found — students not added to accounts.' });
  } else {
    const accountsData = accountsSheet.getDataRange().getValues();
    const existingLRNs = new Set(accountsData.slice(1).map(r => String(r[0]).trim()));

    let accountsAdded = 0;
    for (const student of students) {
      if (existingLRNs.has(student.lrn)) continue;
      accountsSheet.appendRow([student.lrn, student.name, sectionKey, '', '']);
      existingLRNs.add(student.lrn);
      accountsAdded++;
    }

    // Run fillDefaultPasswords
    fillDefaultPasswordsInternal(accountsSheet);

    results.push({
      type:    'success',
      message: `Central Accounts Sheet: ${accountsAdded} student(s) added, passwords auto-filled`
    });
  }

  return { success: true, results, sectionKey };
}

// ── fillDefaultPasswordsInternal ──────────────────────────────
function fillDefaultPasswordsInternal(sheet) {
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    const lrn      = String(data[i][0]).trim();
    const password = String(data[i][3]).trim();
    if (!lrn || password !== '') continue;
    const hash = sha256(lrn + PORTAL_SALT);
    sheet.getRange(i + 1, 4).setValue(hash);
    sheet.getRange(i + 1, 5).setValue('FALSE');
  }
}

// ── getConfigBlock ────────────────────────────────────────────
function getConfigBlock(params) {
  const grade    = parseInt(params.grade);
  const section  = String(params.section).trim();
  const subjects = params.subjects || [];

  const teachersData = getTeachers().teachers;
  const teacherMap   = {};
  for (const t of teachersData) teacherMap[t.id] = t;

  const sectionKey = `Grade ${grade}-${section}`;
  const lines      = [];

  lines.push(`  // ── ${sectionKey} ──`);
  lines.push(`  "${sectionKey}": [`);

  for (const subj of subjects) {
    if (!subj.teacherId) continue;
    const teacher = teacherMap[subj.teacherId];
    if (!teacher || !teacher.url) continue;
    
    // Generate short URL code: first 5 letters of first name + first letter after space
    // Teacher name format: "LastName, FirstName MiddleName"
    const nameParts = teacher.name.split(',');
    let shortCode = '';
    if (nameParts.length >= 2) {
      const firstName = nameParts[1].trim();
      const firstWord = firstName.split(' ')[0];
      const firstFive = firstWord.substring(0, 5);
      const secondLetter = firstName.length > 5 && firstName[5] !== ' ' ? firstName[5] : '';
      // Capitalize first letter, keep rest as generated
      shortCode = firstFive.charAt(0).toUpperCase() + firstFive.slice(1) + secondLetter.toUpperCase();
    }
    
    const tabName = `${subj.prefix}-Grade${grade}-${section}`;
    lines.push(`    { subject: "${subj.name}", url: "${shortCode}", tab: "${tabName}" },`);
  }

  lines.push(`  ],`);

  const block = lines.join('\n');
  return { success: true, block, sectionKey };
}

// ── SHA-256 ───────────────────────────────────────────────────
function sha256(input) {
  const raw = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    input,
    Utilities.Charset.UTF_8
  );
  return raw.map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('');
}

// ── JSON response helper ──────────────────────────────────────
function jsonResponse(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}
// ── Add this function to AdminWebApp.gs ───────────────────────
// This bridges the HTML UI calls to the server-side functions

function handleAdminRequest(jsonStr) {
  const params = JSON.parse(jsonStr);
  const action = params.action || '';

  if (!verifyPin(params.pin || '')) {
    return JSON.stringify({ success: false, error: 'Invalid PIN.' });
  }

  try {
    if (action === 'getTeachers')    return JSON.stringify(getTeachers());
    if (action === 'saveTeacher')    return JSON.stringify(saveTeacher(params));
    if (action === 'deleteTeacher')  return JSON.stringify(deleteTeacher(params));
    if (action === 'importStudents') return JSON.stringify(importStudents(params));
    if (action === 'getConfigBlock') return JSON.stringify(getConfigBlock(params));
    return JSON.stringify({ success: false, error: 'Unknown action.' });
  } catch (err) {
    return JSON.stringify({ success: false, error: err.message });
  }
}
function requestFullDriveAccess() {
  const file = DriveApp.getRootFolder();
  DriveApp.getFileById('1trLCydGswlnO4H-Qkt0XqE_-Or7uqNanEBqHVG-jzhU').makeCopy('test_permission_check');
  // Clean up test copy
  const files = DriveApp.getFilesByName('test_permission_check');
  while(files.hasNext()) files.next().setTrashed(true);
}
