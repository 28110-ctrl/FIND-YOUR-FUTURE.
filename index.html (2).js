/**
 * ============================================================================
 * FIND YOUR FUTURE - Google Apps Script Backend (Code.gs)
 * ระบบค้นหาความชอบ แนะแนวคณะ สาขาวิชา มหาวิทยาลัย และอาชีพในอนาคต
 * ============================================================================
 * วิธีตั้งค่า:
 * 1. สร้างไฟล์ Google Sheets ใหม่ แล้วคัดลอก Spreadsheet ID จาก URL
 * 2. นำค่า Spreadsheet ID จริงมาใส่ในตัวแปร SPREADSHEET_ID ด้านล่าง
 * 3. กด Deploy > New deployment > เลือกประเภท Web app
 *    - Execute as: Me (อีเมลของคุณ)
 *    - Who has access: Anyone (ทุกคน)
 * 4. คัดลอก Web App URL ไปใส่ในไฟล์หน้าเว็บ (ตัวแปร APP_SCRIPT_URL)
 * ============================================================================
 */

// [ใส่ Google Spreadsheet ID หลังสร้างไฟล์]
const SPREADSHEET_ID = '[ใส่ Google Spreadsheet ID หลังสร้างไฟล์]';

// กำหนดโครงสร้างชีตทั้ง 7 ชีต และหัวคอลัมน์มาตรฐาน
const SHEET_DEFINITIONS = {
  Students: {
    prefix: 'STU',
    headers: ['id', 'studentCode', 'fullName', 'grade', 'classroom', 'email', 'interestGroup', 'targetFaculty', 'gpa', 'createdAt', 'updatedAt'],
    required: ['studentCode', 'fullName'],
    uniqueField: 'studentCode'
  },
  Users: {
    prefix: 'USR',
    headers: ['id', 'username', 'displayName', 'role', 'email', 'grade', 'passwordHash', 'salt', 'status', 'createdAt'],
    required: ['username', 'displayName', 'role'],
    uniqueField: 'username'
  },
  QuizResults: {
    prefix: 'QZR',
    headers: ['id', 'studentCode', 'studentName', 'topGroupId', 'topGroupName', 'scoresJson', 'recommendedFaculties', 'recommendedCareers', 'createdAt'],
    required: ['studentName', 'topGroupName'],
    uniqueField: null
  },
  Faculties: {
    prefix: 'FAC',
    headers: ['id', 'groupId', 'groupName', 'facultyName', 'majorName', 'description', 'qualifications', 'skills', 'careers', 'createdAt'],
    required: ['facultyName', 'majorName'],
    uniqueField: 'majorName'
  },
  Universities: {
    prefix: 'UNI',
    headers: ['id', 'name', 'province', 'type', 'faculties', 'majors', 'website', 'tuition', 'admissionInfo', 'createdAt'],
    required: ['name', 'province', 'type'],
    uniqueField: 'name'
  },
  Careers: {
    prefix: 'CAR',
    headers: ['id', 'title', 'groupName', 'duties', 'workStyle', 'skills', 'relatedFaculties', 'createdAt'],
    required: ['title', 'groupName'],
    uniqueField: 'title'
  },
  StudyPlans: {
    prefix: 'PLN',
    headers: ['id', 'studentCode', 'studentName', 'targetFaculty', 'targetMajor', 'targetUniversity', 'futureCareer', 'reason', 'preparation', 'deadline', 'createdAt', 'updatedAt'],
    required: ['targetFaculty', 'targetMajor', 'targetUniversity'],
    uniqueField: null
  }
};

// คอลัมน์ข้อมูลลับที่ห้ามส่งกลับผ่าน API เด็ดขาด
const SENSITIVE_COLUMNS = ['passwordHash', 'salt', 'password'];

/**
 * ตรวจสอบว่ามีการตั้งค่า SPREADSHEET_ID จริงแล้วหรือยัง
 */
function getSpreadsheet() {
  if (!SPREADSHEET_ID || SPREADSHEET_ID.indexOf('[ใส่') !== -1) {
    throw new Error('กรุณาระบุ Google Spreadsheet ID จริงในไฟล์ Code.gs ก่อนใช้งาน');
  }
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

/**
 * 5.1 ตรวจสอบชื่อชีตและหัวคอลัมน์ทั้งหมด หากยังไม่มีให้สร้างโดยอัตโนมัติ
 * สามารถกดรันฟังก์ชันนี้ใน Apps Script Editor ได้ทันทีเมื่อติดตั้งครั้งแรก
 */
function ensureSheetsExist() {
  const ss = getSpreadsheet();

  Object.keys(SHEET_DEFINITIONS).forEach(function (sheetName) {
    const def = SHEET_DEFINITIONS[sheetName];
    let sheet = ss.getSheetByName(sheetName);

    // สร้างชีตใหม่หากยังไม่มี
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
    }

    // ตรวจสอบหัวคอลัมน์แถวที่ 1 หากว่างให้สร้างหัวตารางอัตโนมัติ
    const lastCol = sheet.getLastColumn();
    if (lastCol === 0) {
      sheet.appendRow(def.headers);
      formatHeaderRow(sheet, def.headers.length);
    } else {
      const existingHeaders = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
      const isBlankHeader = existingHeaders.every(function (cell) { return String(cell).trim() === ''; });
      if (isBlankHeader) {
        sheet.getRange(1, 1, 1, def.headers.length).setValues([def.headers]);
        formatHeaderRow(sheet, def.headers.length);
      }
    }
  });

  return ss;
}

/**
 * ตกแต่งแถวหัวตารางให้สอดคล้องกับธีม Pastel Purple ของระบบ
 */
function formatHeaderRow(sheet, colCount) {
  const headerRange = sheet.getRange(1, 1, 1, colCount);
  headerRange
    .setFontWeight('bold')
    .setBackground('#5145B5')
    .setFontColor('#FFFFFF')
    .setHorizontalAlignment('center');
  sheet.setFrozenRows(1);
}

/**
 * ============================================================================
 * 5.2 จุดรับคำขอ HTTP GET สำหรับ JSONP (ปลอดภัย ไม่ใช้ iframe)
 * ============================================================================
 */
function doGet(e) {
  const params = (e && e.parameter) ? e.parameter : {};
  const callback = params.callback || '';

  // 1. ตรวจสอบความปลอดภัยของชื่อ callback ป้องกัน XSS / Script Injection
  if (!callback || !/^[a-zA-Z_$][a-zA-Z0-9_$.]{0,63}$/.test(callback)) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: 'Invalid or missing JSONP callback' }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  // 2. ป้องกันการส่งรหัสผ่านหรือข้อมูลลับผ่าน URL (Query String)
  if (params.password || params.pwd || params.passwordHash) {
    return buildJsonpResponse(callback, {
      status: 'error',
      message: 'ไม่อนุญาตให้ส่งรหัสผ่านผ่าน URL กรุณาใช้การยืนยันตัวตนผ่าน POST'
    });
  }

  try {
    const action = String(params.action || '').trim();
    const sheetName = String(params.sheet || '').trim();
    const role = String(params.role || 'Student').trim();

    // 3. ตรวจสอบ Whitelist ของคำสั่ง (action)
    const allowedActions = ['init', 'read', 'readAll', 'search', 'create', 'update', 'delete'];
    if (allowedActions.indexOf(action) === -1) {
      return buildJsonpResponse(callback, { status: 'error', message: 'คำสั่งไม่ถูกต้อง (Invalid action)' });
    }

    // 4. ตรวจสอบ Whitelist ของชื่อชีต (ยกเว้นคำสั่ง init และ readAll)
    if (action !== 'init' && action !== 'readAll' && !SHEET_DEFINITIONS[sheetName]) {
      return buildJsonpResponse(callback, { status: 'error', message: 'ไม่พบชื่อชีตที่ระบุ (Invalid sheet)' });
    }

    // ตรวจสอบชีตและหัวคอลัมน์อัตโนมัติก่อนทำงาน
    const ss = ensureSheetsExist();

    if (action === 'init') {
      return buildJsonpResponse(callback, {
        status: 'success',
        message: 'ตรวจสอบและสร้างชีตทั้ง 7 ชีตพร้อมหัวคอลัมน์เรียบร้อยแล้ว',
        sheets: Object.keys(SHEET_DEFINITIONS)
      });
    }

    if (action === 'readAll') {
      const allData = {};
      Object.keys(SHEET_DEFINITIONS).forEach(function (name) {
        allData[name] = readSheetRows(ss, name);
      });
      return buildJsonpResponse(callback, { status: 'success', data: allData });
    }

    if (action === 'read') {
      const rows = readSheetRows(ss, sheetName);
      return buildJsonpResponse(callback, { status: 'success', sheet: sheetName, data: rows });
    }

    if (action === 'search') {
      const keyword = String(params.q || '').trim().toLowerCase();
      const rows = readSheetRows(ss, sheetName);
      const filtered = !keyword ? rows : rows.filter(function (row) {
        return Object.keys(row).some(function (key) {
          return String(row[key]).toLowerCase().indexOf(keyword) !== -1;
        });
      });
      return buildJsonpResponse(callback, { status: 'success', sheet: sheetName, data: filtered });
    }

    // 5. ตรวจสอบสิทธิ์ Admin สำหรับการแก้ไข/ลบข้อมูลหลักของระบบ
    const adminOnlySheets = ['Students', 'Users', 'Faculties', 'Universities', 'Careers'];
    if ((action === 'update' || action === 'delete') && adminOnlySheets.indexOf(sheetName) !== -1 && role !== 'Admin') {
      return buildJsonpResponse(callback, {
        status: 'error',
        message: 'สิทธิ์ไม่เพียงพอ เฉพาะผู้ดูแลระบบ (Admin) เท่านั้นที่สามารถแก้ไขหรือลบข้อมูลส่วนนี้ได้'
      });
    }

    // ใช้ LockService ป้องกันข้อมูลชนกันเมื่อมีการบันทึกพร้อมกันหลายคน
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);

    try {
      if (action === 'create') {
        const payload = safeJsonParse(params.data);
        const created = createSheetRow(ss, sheetName, payload);
        return buildJsonpResponse(callback, created);
      }

      if (action === 'update') {
        const payload = safeJsonParse(params.data);
        const updated = updateSheetRow(ss, sheetName, payload);
        return buildJsonpResponse(callback, updated);
      }

      if (action === 'delete') {
        const recordId = String(params.id || '').trim();
        const deleted = deleteSheetRow(ss, sheetName, recordId);
        return buildJsonpResponse(callback, deleted);
      }
    } finally {
      lock.releaseLock();
    }

  } catch (error) {
    return buildJsonpResponse(callback, { status: 'error', message: error.message });
  }
}

/**
 * ============================================================================
 * จุดรับคำขอ HTTP POST สำหรับการเข้าสู่ระบบ / สมัครสมาชิก (ไม่ส่งรหัสผ่านทาง URL)
 * ============================================================================
 */
function doPost(e) {
  try {
    const body = safeJsonParse(e && e.postData ? e.postData.contents : '{}');
    const action = String(body.action || '').trim();
    const ss = ensureSheetsExist();

    if (action === 'login') {
      return handleUserLogin(ss, body.username, body.password);
    }

    if (action === 'register') {
      return handleUserRegister(ss, body);
    }

    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: 'Unsupported POST action' }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * สร้างผลลัพธ์รูปแบบ JSONP
 */
function buildJsonpResponse(callback, payloadObj) {
  const jsOutput = callback + '(' + JSON.stringify(payloadObj) + ');';
  return ContentService
    .createTextOutput(jsOutput)
    .setMimeType(ContentService.MimeType.JAVASCRIPT);
}

/**
 * แปลง JSON อย่างปลอดภัย
 */
function safeJsonParse(str) {
  if (!str) return {};
  try {
    return JSON.parse(str);
  } catch (e) {
    throw new Error('รูปแบบข้อมูล JSON ไม่ถูกต้อง');
  }
}

/**
 * อ่านข้อมูลทั้งหมดจากชีต และกรองคอลัมน์ข้อมูลลับออกเสมอ
 */
function readSheetRows(ss, sheetName) {
  const sheet = ss.getSheetByName(sheetName);
  const values = sheet.getDataRange().getValues();
  if (values.length <= 1) return [];

  const headers = values[0];
  const result = [];

  for (let i = 1; i < values.length; i++) {
    const rowObj = {};
    let hasValue = false;

    headers.forEach(function (header, colIdx) {
      if (SENSITIVE_COLUMNS.indexOf(header) === -1) {
        rowObj[header] = values[i][colIdx];
        if (String(values[i][colIdx]).trim() !== '') hasValue = true;
      }
    });

    if (hasValue) result.push(rowObj);
  }

  return result;
}

/**
 * เพิ่มข้อมูลใหม่: ตรวจสอบข้อมูลจำเป็น + ป้องกันข้อมูลซ้ำ + สร้างรหัสอัตโนมัติ
 */
function createSheetRow(ss, sheetName, payload) {
  const def = SHEET_DEFINITIONS[sheetName];
  const sheet = ss.getSheetByName(sheetName);
  const values = sheet.getDataRange().getValues();
  const headers = values[0];

  // 1. ตรวจสอบฟิลด์บังคับ
  for (let i = 0; i < def.required.length; i++) {
    const reqKey = def.required[i];
    if (!payload[reqKey] || String(payload[reqKey]).trim() === '') {
      return { status: 'error', message: 'กรุณากรอกข้อมูลที่จำเป็นให้ครบถ้วน (' + reqKey + ')' };
    }
  }

  // 2. ตรวจสอบข้อมูลซ้ำ (Duplicate Prevention)
  if (def.uniqueField && payload[def.uniqueField]) {
    const uniqueColIdx = headers.indexOf(def.uniqueField);
    const inputVal = String(payload[def.uniqueField]).trim().toLowerCase();

    if (uniqueColIdx !== -1) {
      for (let r = 1; r < values.length; r++) {
        if (String(values[r][uniqueColIdx]).trim().toLowerCase() === inputVal) {
          return {
            status: 'error',
            message: 'พบข้อมูลซ้ำในระบบ (' + def.uniqueField + ': ' + payload[def.uniqueField] + ')'
          };
        }
      }
    }
  }

  // 3. สร้างรหัสประจำรายการอัตโนมัติ (เช่น STU-0001)
  const nextNumber = values.length;
  const autoId = def.prefix + '-' + String(nextNumber).padStart(4, '0') + '-' + Date.now().toString().slice(-3);
  const nowStr = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');

  payload.id = autoId;
  payload.createdAt = nowStr;
  if (headers.indexOf('updatedAt') !== -1) payload.updatedAt = nowStr;

  // ป้องกันการบันทึกรหัสผ่านธรรมดาผ่านช่องทางนี้
  delete payload.password;
  delete payload.passwordHash;
  delete payload.salt;

  const rowToInsert = headers.map(function (h) {
    return payload[h] !== undefined ? payload[h] : '';
  });

  sheet.appendRow(rowToInsert);

  return {
    status: 'success',
    message: 'บันทึกข้อมูลเรียบร้อยแล้ว',
    id: autoId,
    data: sanitizeObject(payload)
  };
}

/**
 * แก้ไขข้อมูลตาม ID
 */
function updateSheetRow(ss, sheetName, payload) {
  if (!payload.id) {
    return { status: 'error', message: 'ไม่พบรหัสรายการ (ID) ที่ต้องการแก้ไข' };
  }

  const sheet = ss.getSheetByName(sheetName);
  const values = sheet.getDataRange().getValues();
  const headers = values[0];
  const idColIdx = headers.indexOf('id');
  const nowStr = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');

  for (let r = 1; r < values.length; r++) {
    if (String(values[r][idColIdx]).trim() === String(payload.id).trim()) {
      payload.updatedAt = nowStr;
      const updatedRow = headers.map(function (h, cIdx) {
        if (SENSITIVE_COLUMNS.indexOf(h) !== -1) return values[r][cIdx];
        return payload[h] !== undefined ? payload[h] : values[r][cIdx];
      });

      sheet.getRange(r + 1, 1, 1, headers.length).setValues([updatedRow]);
      return {
        status: 'success',
        message: 'อัปเดตข้อมูลสำเร็จ',
        data: sanitizeObject(payload)
      };
    }
  }

  return { status: 'error', message: 'ไม่พบข้อมูลที่ต้องการแก้ไขในระบบ' };
}

/**
 * ลบข้อมูลตาม ID
 */
function deleteSheetRow(ss, sheetName, recordId) {
  if (!recordId) {
    return { status: 'error', message: 'ไม่พบรหัสรายการ (ID) ที่ต้องการลบ' };
  }

  const sheet = ss.getSheetByName(sheetName);
  const values = sheet.getDataRange().getValues();
  const idColIdx = values[0].indexOf('id');

  for (let r = 1; r < values.length; r++) {
    if (String(values[r][idColIdx]).trim() === String(recordId).trim()) {
      sheet.deleteRow(r + 1);
      return { status: 'success', message: 'ลบข้อมูลเรียบร้อยแล้ว', id: recordId };
    }
  }

  return { status: 'error', message: 'ไม่พบข้อมูลที่ต้องการลบ' };
}

/**
 * ============================================================================
 * ระบบยืนยันตัวตน (ไม่เก็บรหัสผ่านเป็นข้อความธรรมดา ใช้ SHA-256 + Salt)
 * ============================================================================
 */
function hashPasswordWithSalt(password, salt) {
  const rawBytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + ':' + password);
  return rawBytes.map(function (b) {
    const val = (b < 0) ? b + 256 : b;
    return ('0' + val.toString(16)).slice(-2);
  }).join('');
}

function handleUserRegister(ss, body) {
  const username = String(body.username || '').trim();
  const password = String(body.password || '');
  const displayName = String(body.displayName || '').trim();
  const role = (body.role === 'Admin') ? 'Admin' : 'Student';

  if (!username || !password || !displayName) {
    return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: 'กรุณากรอกข้อมูลให้ครบถ้วน' }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  const sheet = ss.getSheetByName('Users');
  const values = sheet.getDataRange().getValues();
  const headers = values[0];
  const userColIdx = headers.indexOf('username');

  for (let r = 1; r < values.length; r++) {
    if (String(values[r][userColIdx]).toLowerCase() === username.toLowerCase()) {
      return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: 'ชื่อผู้ใช้งานนี้ถูกใช้แล้ว' }))
        .setMimeType(ContentService.MimeType.JSON);
    }
  }

  const salt = Utilities.getUuid();
  const passwordHash = hashPasswordWithSalt(password, salt);
  const newId = 'USR-' + String(values.length).padStart(4, '0');
  const nowStr = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');

  const record = {
    id: newId,
    username: username,
    displayName: displayName,
    role: role,
    email: String(body.email || '').trim(),
    grade: String(body.grade || '').trim(),
    passwordHash: passwordHash,
    salt: salt,
    status: 'active',
    createdAt: nowStr
  };

  sheet.appendRow(headers.map(function (h) { return record[h] || ''; }));

  return ContentService.createTextOutput(JSON.stringify({
    status: 'success',
    message: 'ลงทะเบียนสำเร็จ',
    user: sanitizeObject(record)
  })).setMimeType(ContentService.MimeType.JSON);
}

function handleUserLogin(ss, username, password) {
  const sheet = ss.getSheetByName('Users');
  const values = sheet.getDataRange().getValues();
  const headers = values[0];

  const userIdx = headers.indexOf('username');
  const hashIdx = headers.indexOf('passwordHash');
  const saltIdx = headers.indexOf('salt');

  for (let r = 1; r < values.length; r++) {
    if (String(values[r][userIdx]).trim() === String(username || '').trim()) {
      const salt = String(values[r][saltIdx]);
      const expectedHash = String(values[r][hashIdx]);
      const actualHash = hashPasswordWithSalt(String(password || ''), salt);

      if (actualHash === expectedHash) {
        const userObj = {};
        headers.forEach(function (h, i) {
          if (SENSITIVE_COLUMNS.indexOf(h) === -1) userObj[h] = values[r][i];
        });
        return ContentService.createTextOutput(JSON.stringify({
          status: 'success',
          message: 'เข้าสู่ระบบสำเร็จ',
          user: userObj
        })).setMimeType(ContentService.MimeType.JSON);
      }
    }
  }

  return ContentService.createTextOutput(JSON.stringify({
    status: 'error',
    message: 'ชื่อผู้ใช้งานหรือรหัสผ่านไม่ถูกต้อง'
  })).setMimeType(ContentService.MimeType.JSON);
}

/**
 * ลบคีย์ที่เป็นข้อมูลลับออกจาก Object ก่อนส่งกลับ
 */
function sanitizeObject(obj) {
  const clean = {};
  Object.keys(obj).forEach(function (k) {
    if (SENSITIVE_COLUMNS.indexOf(k) === -1) clean[k] = obj[k];
  });
  return clean;
}