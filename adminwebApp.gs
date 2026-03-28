// ============================================================
// BNHS GRADE PORTAL — ADMIN WEB APP
// Version: 1.1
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
const ADMIN_SALT = 'admin_bnhs';
const ADMIN_PIN_HASH = '0104469f83c0b8c4e0f099357629db331d3ab6a8d470ef8046e973bfae3fd272';
const PORTAL_SALT = 'baganga_nhs_2025';
const CENTRAL_SHEET_NAME = 'Accounts';

// JHS Subjects (Grade 7-10)
const JHS_SUBJECTS = [
  { name: 'Mathematics', prefix: 'Math' },
  { name: 'Science', prefix: 'Science' },
  { name: 'English', prefix: 'English' },
  { name: 'Filipino', prefix: 'Filipino' },
  { name: 'Araling Panlipunan', prefix: 'AP' },
  { name: 'Edukasyon sa Pagpapakatao', prefix: 'EsP' },
  { name: 'Technology and Livelihood Education', prefix: 'TLE' },
  { name: 'Music and Arts', prefix: 'MusicArts' },
  { name: 'PE and Health', prefix: 'PEHealth' },
];

// Section registry
const SECTION_REGISTRY = {
  7: ['Courage', 'Piety'],
  8: ['Agila', 'Kalapati'],
  9: ['Jacinto', 'Malvar'],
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
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let customSections = {};
  try {
    const regSheet = ss.getSheetByName('SectionRegistry');
    if (regSheet) {
      const data = regSheet.getDataRange().getValues();
      for (let i = 1; i < data.length; i++) {
        const grade = parseInt(data[i][0]);
        const section = String(data[i][1]).trim();
        if (grade && section) {
          if (!customSections[grade]) customSections[grade] = [];
          customSections[grade].push(section);
        }
      }
    }
  } catch (_) {}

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

  const data = sheet.getDataRange().getValues();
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
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('Teachers');
  if (!sheet) {
    sheet = ss.insertSheet('Teachers');
    sheet.appendRow(['ID', 'Name', 'Subject API URL', 'Spreadsheet ID', 'Date Added']);
    sheet.setFrozenRows(1);
  }

  const name = String(params.name || '').trim();
  const url  = String(params.url  || '').trim();
  const ssId = String(params.ssId || '').trim();

  if (!name) return { success: false, error: 'Teacher name is required.' };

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

  sheet.appendRow([id, name, url, ssId, new Date()]);
  return { success: true, message: 'Teacher added.', id };
}

function deleteTeacher(params) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Teachers');
  if (!sheet) return { success: false, error: 'Teachers sheet not found.' };

  const id = String(params.id || '').trim();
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
function importStudents(params) {
  const grade    = parseInt(params.grade);
  const section  = String(params.section).trim();
  const subjects = params.subjects || [];
  const students = params.students || [];
  const results  = [];

  if (!grade || !section) return { success: false, error: 'Grade and section are required.' };
  if (students.length === 0) return { success: false, error: 'No students to import.' };

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sectionKey = `Grade ${grade}-${section}`;

  const teachersData = getTeachers().teachers;
  const teacherMap = {};
  for (const t of teachersData) teacherMap[t.id] = t;

  const teacherSubjects = {};
  for (const subj of subjects) {
    if (!subj.teacherId) continue;
    if (!teacherSubjects[subj.teacherId]) teacherSubjects[subj.teacherId] = [];
    teacherSubjects[subj.teacherId].push(subj);
  }

  for (const teacherId of Object.keys(teacherSubjects)) {
    const teacher  = teacherMap[teacherId];
    if (!teacher) continue;
    const subjList = teacherSubjects[teacherId];

    let teacherSS;
    if (teacher.ssId) {
      try { teacherSS = SpreadsheetApp.openById(teacher.ssId); } catch (_) { teacherSS = null; }
    }

    if (!teacherSS) {
      const TEMPLATE_ID = '1trLCydGswlnO4H-Qkt0XqE_-Or7uqNanEBqHVG-jzhU';
      const templateFile = DriveApp.getFileById(TEMPLATE_ID);
      const copiedFile   = templateFile.makeCopy(`BNHS Grade Portal — ${teacher.name}`);
      const newId        = copiedFile.getId();
      teacherSS = SpreadsheetApp.openById(newId);

      saveTeacher({ pin: params.pin, id: teacherId, name: teacher.name, url: '', ssId: newId });
      teacher.ssId = newId;

      results.push({ type: 'info', message: `Created spreadsheet for ${teacher.name} (copied from template)` });
      results.push({ type: 'info', message: `⚠️ Open the new spreadsheet → Apps Script → Deploy as Web App → paste the URL back into the Teacher record` });
    }

    for (const subj of subjList) {
      const tabName = `${subj.prefix}-Grade${grade}-${section}`;
      let tabSheet  = teacherSS.getSheetByName(tabName);
      if (!tabSheet) {
        tabSheet = teacherSS.insertSheet(tabName);
        tabSheet.appendRow(['LRN', 'Full name', 'Q1', 'Q2', 'Q3', 'Q4']);
        tabSheet.setFrozenRows(1);
        tabSheet.getRange(1, 1, 1, 6).setFontWeight('bold');
        tabSheet.setColumnWidth(1, 140);
        tabSheet.setColumnWidth(2, 220);
        results.push({ type: 'info', message: `Created tab: ${tabName}` });
      }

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
        type: 'success',
        message: `${tabName}: ${added} student(s) added${added < students.length ? `, ${students.length - added} already existed` : ''}`
      });
    }

    if (teacher.email) {
      try { teacherSS.addEditor(teacher.email); results.push({ type: 'info', message: `Shared with ${teacher.email}` }); } catch (_) {}
    }
  }

  const accountsSheet = ss.getSheetByName(CENTRAL_SHEET_NAME);
  if (!accountsSheet) {
    results.push({ type: 'error', message: 'Central Accounts Sheet not found — students not added to accounts.' });
  } else {
    const accountsData = accountsSheet.getDataRange().getValues();
    const existingLRNs = new Set(accountsData.slice(1).map(r => String(r[0]).trim()));
    let accountsAdded  = 0;
    for (const student of students) {
      if (existingLRNs.has(student.lrn)) continue;
      accountsSheet.appendRow([student.lrn, student.name, sectionKey, '', '']);
      existingLRNs.add(student.lrn);
      accountsAdded++;
    }
    fillDefaultPasswordsInternal(accountsSheet);
    results.push({ type: 'success', message: `Central Accounts Sheet: ${accountsAdded} student(s) added, passwords auto-filled` });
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
// URL placeholder: first 5 letters of word1 + first letter of word2,
// uppercased. E.g. "Dela Cruz, Maria" → "YOUR_DELAC_API_URL"
//                  "Santos, Juan"     → "YOUR_SANTOS_API_URL"
//                  "Reyes"            → "YOUR_REYES_API_URL"
//
// Tab format: prefix-GradeN-Section  (matches what importStudents creates)
// E.g. Science, Grade 9, Jacinto → "Science-Grade9-Jacinto"
//      Araling Panlipunan         → "AP-Grade9-Jacinto"
//      TLE                        → "TLE-Grade9-Jacinto"
// ─────────────────────────────────────────────────────────────
function getConfigBlock(params) {
  const grade    = parseInt(params.grade);
  const section  = String(params.section).trim();
  const subjects = params.subjects || [];

  const teachersData = getTeachers().teachers;
  const teacherMap   = {};
  for (const t of teachersData) teacherMap[t.id] = t;

  const sectionKey = `Grade ${grade}-${section}`;

  const lines = [];
  lines.push(`  // ── ${sectionKey} ──`);
  lines.push(`  "${sectionKey}": [`);

  for (const subj of subjects) {
    if (!subj.teacherId) continue;
    const teacher = teacherMap[subj.teacherId];
    if (!teacher) continue;

    // ── Build URL placeholder from teacher name ──────────────
    // Teacher name may be "Dela Cruz, Maria" or "Maria Dela Cruz"
    // Strip commas, split on whitespace, take meaningful words
    const cleanName  = teacher.name.replace(/,/g, ' ');
    const words      = cleanName.trim().split(/\s+/).filter(w => w.length > 0);
    const word1      = words[0] || 'Teacher';
    const word2      = words[1] || '';
    // Take up to 5 chars of word1 + first char of word2
    const part1      = word1.substring(0, 5);
    const part2      = word2.substring(0, 1);
    // Title-case the combined slug: capitalize first letter, rest uppercase
    const slug       = (part1 + part2).toUpperCase();
    const urlPlaceholder = `YOUR_${slug}_API_URL`;

    // ── Build tab name using prefix — matches importStudents ────
    const tabName = `${subj.prefix}-Grade${grade}-${section}`;

    lines.push(`    { subject: "${subj.name}", url: "${urlPlaceholder}", tab: "${tabName}" },`);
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

// ── handleAdminRequest — bridges HTML → server functions ──────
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
