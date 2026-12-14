/**
 * FIND YOUR FUTURE - Google Apps Script Backend (JSONP API)
 * รองรับการสร้างชีตอัตโนมัติ 7 ชีต และการทำงานแบบ CRUD ผ่าน JSONP ที่ปลอดภัย
 */

// [ใส่ Google Spreadsheet ID หลังสร้างไฟล์]
const SPREADSHEET_ID = '[ใส่ Google Spreadsheet ID หลังสร้างไฟล์]';

// กำหนดโครงสร้างชีตและหัวคอลัมน์ทั้ง 7 ชีต
const SHEET_SCHEMAS = {
  Students: ['id', 'studentCode', 'fullName', 'grade', 'classroom', 'email', 'interestGroup', 'targetFaculty', 'gpa', 'createdAt'],
  Users: ['id', 'username', 'displayName', 'role', 'email', 'status', 'createdAt'],
  QuizResults: ['id', 'studentName', 'topGroup', 'scoresJson', 'recommendedFaculty', 'createdAt'],
  Faculties: ['id', 'groupName', 'facultyName', 'majorName', 'description', 'qualifications', 'skills', 'careers'],
  Universities: ['id', 'name', 'province', 'type', 'faculties', 'majors', 'website', 'tuition', 'admissionInfo'],
  Careers: ['id', 'title', 'groupName', 'duties', 'workStyle', 'skills', 'relatedFaculties'],
  StudyPlans: ['id', 'studentName', 'targetFaculty', 'targetMajor', 'targetUniversity', 'futureCareer', 'reason', 'preparation', 'deadline', 'createdAt']
};

/**
 * ตรวจสอบและสร้างชีต + หัวคอลัมน์อัตโนมัติหากยังไม่มี
 */
function ensureSheetsExist() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  Object.keys(SHEET_SCHEMAS).forEach(sheetName => {
    let sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
      sheet.appendRow(SHEET_SCHEMAS[sheetName]);
      sheet.getRange(1, 1, 1, SHEET_SCHEMAS[sheetName].length)
           .setFontWeight('bold')
           .setBackground('#E8E7FF')
           .setFontColor('#292344');
      sheet.setFrozenRows(1);
    }
  });
  return ss;
}

/**
 * จุดรับคำขอ HTTP GET (รองรับ JSONP Callback อย่างปลอดภัย)
 */
function doGet(e) {
  const params = e.parameter || {};
  const callback = params.callback || '';

  // ตรวจสอบความปลอดภัยของชื่อ callback (อนุญาตเฉพาะตัวอักษร ตัวเลข _ และ $)
  if (!callback || !/^[a-zA-Z0-9_$]{1,64}$/.test(callback)) {
    return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: 'Invalid callback parameter' }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  try {
    const action = params.action || '';
    const sheetName = params.sheet || '';

    // ตรวจสอบว่าชื่อชีตอยู่ในรายการที่อนุญาต (Whitelist)
    if (sheetName && !SHEET_SCHEMAS[sheetName]) {
      return createJsonpResponse(callback, { status: 'error', message: 'Invalid sheet name' });
    }

    const ss = ensureSheetsExist();
    let result = {};

    switch (action) {
      case 'read':
        result = readSheetData(ss, sheetName);
        break;
      case 'create':
        const createPayload = JSON.parse(params.data || '{}');
        result = createRecord(ss, sheetName, createPayload);
        break;
      case 'update':
        const updatePayload = JSON.parse(params.data || '{}');
        result = updateRecord(ss, sheetName, updatePayload);
        break;
      case 'delete':
        result = deleteRecord(ss, sheetName, params.id);
        break;
      case 'init':
        result = { status: 'success', message: 'Sheets initialized successfully' };
        break;
      default:
        result = { status: 'error', message: 'Unsupported action' };
    }

    return createJsonpResponse(callback, result);
  } catch (err) {
    return createJsonpResponse(callback, { status: 'error', message: err.message });
  }
}

/**
 * สร้าง Response รูปแบบ JSONP
 */
function createJsonpResponse(callback, dataObj) {
  const output = `${callback}(${JSON.stringify(dataObj)})`;
  return ContentService.createTextOutput(output).setMimeType(ContentService.MimeType.JAVASCRIPT);
}

/**
 * อ่านข้อมูลทั้งหมดจากชีต (จำกัดไม่ส่งคอลัมน์ที่เป็นข้อมูลลับ)
 */
function readSheetData(ss, sheetName) {
  const sheet = ss.getSheetByName(sheetName);
  const values = sheet.getDataRange().getValues();
  if (values.length <= 1) return { status: 'success', data: [] };

  const headers = values[0];
  const rows = values.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, i) => {
      if (h.toLowerCase() !== 'password') obj[h] = row[i];
    });
    return obj;
  });

  return { status: 'success', data: rows };
}

/**
 * เพิ่มข้อมูลใหม่ + สร้างรหัสอัตโนมัติ + ป้องกันข้อมูลซ้ำ
 */
function createRecord(ss, sheetName, payload) {
  const sheet = ss.getSheetByName(sheetName);
  const headers = SHEET_SCHEMAS[sheetName];
  const values = sheet.getDataRange().getValues();

  // ตรวจสอบข้อมูลซ้ำสำหรับชีต Students (เช็ค studentCode)
  if (sheetName === 'Students' && payload.studentCode) {
    const codeIdx = headers.indexOf('studentCode');
    const isDup = values.slice(1).some(r => String(r[codeIdx]) === String(payload.studentCode));
    if (isDup) return { status: 'error', message: 'รหัสนักเรียนนี้มีอยู่ในระบบแล้ว' };
  }

  const prefix = sheetName.substring(0, 3).toUpperCase();
  const newId = `${prefix}-${Date.now().toString().slice(-6)}`;
  payload.id = newId;
  payload.createdAt = new Date().toISOString().split('T')[0];

  const newRow = headers.map(h => payload[h] !== undefined ? payload[h] : '');
  sheet.appendRow(newRow);

  return { status: 'success', message: 'บันทึกข้อมูลสำเร็จ', id: newId, data: payload };
}

/**
 * แก้ไขข้อมูลตาม ID
 */
function updateRecord(ss, sheetName, payload) {
  if (!payload.id) return { status: 'error', message: 'ไม่พบรหัสรายการที่ต้องการแก้ไข' };
  const sheet = ss.getSheetByName(sheetName);
  const headers = SHEET_SCHEMAS[sheetName];
  const values = sheet.getDataRange().getValues();

  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(payload.id)) {
      const updatedRow = headers.map((h, idx) => payload[h] !== undefined ? payload[h] : values[i][idx]);
      sheet.getRange(i + 1, 1, 1, headers.length).setValues([updatedRow]);
      return { status: 'success', message: 'อัปเดตข้อมูลสำเร็จ', data: payload };
    }
  }
  return { status: 'error', message: 'ไม่พบข้อมูลที่ต้องการแก้ไข' };
}

/**
 * ลบข้อมูลตาม ID
 */
function deleteRecord(ss, sheetName, id) {
  if (!id) return { status: 'error', message: 'ไม่พบรหัสรายการที่ต้องการลบ' };
  const sheet = ss.getSheetByName(sheetName);
  const values = sheet.getDataRange().getValues();

  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(id)) {
      sheet.deleteRow(i + 1);
      return { status: 'success', message: 'ลบข้อมูลสำเร็จ' };
    }
  }
  return { status: 'error', message: 'ไม่พบข้อมูลที่ต้องการลบ' };
}