// ==========================================
// 1. ตั้งค่าเริ่มต้น & สร้างฐานข้อมูลอัตโนมัติ
// ==========================================
const SPREADSHEET = SpreadsheetApp.getActiveSpreadsheet();

function initDatabase() {
  const sheets = {
    Users: ['user_id', 'username', 'password', 'fullname', 'role'],
    Indicators: ['id', 'parent_id', 'level', 'code', 'title', 'description', 'max_score'],
    Reports: ['report_id', 'user_id', 'indicator_id', 'action_taken', 'updated_at'],
    Evidences: ['evidence_id', 'report_id', 'type', 'file_name', 'url']
  };

  for (let name in sheets) {
    let sheet = SPREADSHEET.getSheetByName(name);
    if (!sheet) {
      sheet = SPREADSHEET.insertSheet(name);
      sheet.appendRow(sheets[name]);
      // สร้าง User เริ่มต้น
      if (name === 'Users') {
        sheet.appendRow(['U001', 'admin', '1234', 'ผู้ดูแลระบบ', 'admin']);
      }
    }
  }
}

// ==========================================
// 2. API Endpoints (รองรับ CORS สำหรับ GitHub Pages)
// ==========================================
function doGet(e) {
  return ContentService.createTextOutput(JSON.stringify({ status: 'ok', message: 'PA WebApp API is running' }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    initDatabase();
    const data = JSON.parse(e.postData.contents);
    const action = data.action;
    let result = { success: false, message: 'Unknown action' };

    if (action === 'login') result = handleLogin(data);
    else if (action === 'getIndicators') result = getIndicators();
    else if (action === 'saveIndicator') result = saveIndicator(data);
    else if (action === 'deleteIndicator') result = deleteIndicator(data);
    else if (action === 'getReports') result = getReports(data.user_id);
    else if (action === 'saveReport') result = saveReport(data);

    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ success: false, message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// Helper: อ่านข้อมูล Sheet เป็น Array of Objects
function getSheetData(sheetName) {
  const sheet = SPREADSHEET.getSheetByName(sheetName);
  const rows = sheet.getDataRange().getValues();
  if (rows.length <= 1) return [];
  const headers = rows[0];
  return rows.slice(1).map(row => {
    let obj = {};
    headers.forEach((h, i) => obj[h] = row[i]);
    return obj;
  });
}

// ==========================================
// 3. ระบบ Login
// ==========================================
function handleLogin(data) {
  const users = getSheetData('Users');
  const user = users.find(u => String(u.username) === String(data.username) && String(u.password) === String(data.password));
  if (user) {
    return {
      success: true,
      user: { user_id: user.user_id, username: user.username, fullname: user.fullname, role: user.role }
    };
  }
  return { success: false, message: 'ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง' };
}

// ==========================================
// 4. ระบบจัดการตัวชี้วัด (ด้าน / ตัวชี้วัดหลัก / ย่อย)
// ==========================================
function getIndicators() {
  return { success: true, data: getSheetData('Indicators') };
}

function saveIndicator(data) {
  const sheet = SPREADSHEET.getSheetByName('Indicators');
  const id = data.id || 'IND_' + new Date().getTime();
  sheet.appendRow([
    id,
    data.parent_id || '',
    data.level || 1,
    data.code || '',
    data.title || '',
    data.description || '',
    data.max_score || ''
  ]);
  return { success: true, message: 'บันทึกตัวชี้วัดสำเร็จ', id: id };
}

function deleteIndicator(data) {
  const sheet = SPREADSHEET.getSheetByName('Indicators');
  const rows = sheet.getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) {
    if (rows[i][0] === data.id || rows[i][1] === data.id) {
      sheet.deleteRow(i + 1);
    }
  }
  return { success: true, message: 'ลบข้อมูลเรียบร้อย' };
}

// ==========================================
// 5. ระบบรายงานผลการดำเนินงาน & หลักฐาน
// ==========================================
function getReports(userId) {
  const reports = getSheetData('Reports').filter(r => r.user_id === userId);
  const evidences = getSheetData('Evidences');
  const merged = reports.map(r => {
    r.evidences = evidences.filter(ev => ev.report_id === r.report_id);
    return r;
  });
  return { success: true, data: merged };
}

function saveReport(data) {
  const reportSheet = SPREADSHEET.getSheetByName('Reports');
  const evSheet = SPREADSHEET.getSheetByName('Evidences');
  const rows = reportSheet.getDataRange().getValues();
  
  let reportId = '';
  let rowIndex = -1;

  // เช็คว่าเคยรายงานตัวชี้วัดนี้หรือยัง ถ้าเคยให้ทับของเดิม
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][1] === data.user_id && rows[i][2] === data.indicator_id) {
      reportId = rows[i][0];
      rowIndex = i + 1;
      break;
    }
  }

  const now = new Date().toLocaleString('th-TH');
  if (rowIndex > 0) {
    reportSheet.getRange(rowIndex, 4).setValue(data.action_taken);
    reportSheet.getRange(rowIndex, 5).setValue(now);
  } else {
    reportId = 'REP_' + new Date().getTime();
    reportSheet.appendRow([reportId, data.user_id, data.indicator_id, data.action_taken, now]);
  }

  // บันทึกหลักฐานเพิ่มเติม (รองรับทั้งลิงก์และอัปโหลดไฟล์ Base64)
  if (data.evidence_url && data.evidence_name) {
    const evId = 'EV_' + new Date().getTime();
    evSheet.appendRow([evId, reportId, 'link', data.evidence_name, data.evidence_url]);
  }
  
  if (data.file_base64 && data.file_name) {
    const folderName = 'PA_Evidences';
    const folders = DriveApp.getFoldersByName(folderName);
    const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName);
    
    const contentType = data.file_base64.substring(5, data.file_base64.indexOf(';'));
    const base64Data = data.file_base64.substr(data.file_base64.indexOf('base64,') + 7);
    const blob = Utilities.newBlob(Utilities.base64Decode(base64Data), contentType, data.file_name);
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    
    const evId = 'EV_' + new Date().getTime();
    evSheet.appendRow([evId, reportId, 'file', data.file_name, file.getUrl()]);
  }

  return { success: true, message: 'บันทึกรายงานและหลักฐานเรียบร้อย' };
}