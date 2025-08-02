const SHEET_ID = '1zwi-oIQ43ezPx8Yxwh_-O8l3DzQGDGnLHPBs-cl48HA';

// ฟังก์ชันหลักสำหรับจัดการ HTTP requests (doPost)
// ให้เปลี่ยนชื่อเป็น saveAllDataToSheets
function saveAllDataToSheets(data) {
  try {
    if (!data || !data.students || !Array.isArray(data.students)) {
      return {
        success: false,
        message: 'รูปแบบข้อมูลไม่ถูกต้อง: ไม่พบคุณสมบัติ students'
      };
    }
    const spreadsheet = SpreadsheetApp.openById(SHEET_ID);
    if (!spreadsheet) {
      throw new Error('ไม่สามารถเปิด Google Sheets ได้ กรุณาตรวจสอบ SHEET_ID และสิทธิ์การเข้าถึง');
    }
    setupSheets(spreadsheet);
    let rowsAdded = 0;
    data.students.forEach((student) => {
      saveStudentData(spreadsheet, student);
      saveSkillData(spreadsheet, student);
      savePhysicalData(spreadsheet, student);
      saveBehaviorData(spreadsheet, student);
      saveSatisfactionData(spreadsheet, student);
      rowsAdded++;
    });
    saveSummaryData(spreadsheet, data.summary);
    return {
      success: true,
      message: 'บันทึกข้อมูลสำเร็จ',
      rowsAdded: rowsAdded,
      timestamp: new Date().toLocaleString('th-TH')
    };
  } catch (error) {
    console.error('Error in saveAllDataToSheets:', error);
    return {
      success: false,
      message: 'เกิดข้อผิดพลาด: ' + error.toString()
    };
  }
}

// ฟังก์ชันสำหรับจัดการ GET requests
function doGet(e) {
  if (e.parameter.action === 'getCriteria') {
    return ContentService
      .createTextOutput(JSON.stringify(getEvaluationCriteria()))
      .setMimeType(ContentService.MimeType.JSON);
  }
  return HtmlService.createHtmlOutputFromFile('index');
}

// ฟังก์ชันบันทึกข้อมูลลง Google Sheets
function saveToSheet(data) {
  try {
    const spreadsheet = SpreadsheetApp.openById(SHEET_ID);
    if (!spreadsheet) {
      throw new Error('ไม่สามารถเปิด Google Sheets ได้ กรุณาตรวจสอบ SHEET_ID และสิทธิ์การเข้าถึง');
    }
    setupSheets(spreadsheet);
    let rowsAdded = 0;
    data.students.forEach((student) => {
      saveStudentData(spreadsheet, student);
      saveSkillData(spreadsheet, student);
      savePhysicalData(spreadsheet, student);
      saveBehaviorData(spreadsheet, student);
      saveSatisfactionData(spreadsheet, student);
      rowsAdded++;
    });
    saveSummaryData(spreadsheet, data.summary);
    return { rowsAdded: rowsAdded };
  } catch (error) {
    console.error('Error in saveToSheet:', error);
    throw error;
  }
}

// ฟังก์ชันตั้งค่า sheets
function setupSheets(spreadsheet) {
  const sheetNames = [
    'StudentData',
    'VolleyballSkills', 
    'PhysicalFitness',
    'Behavior',
    'Satisfaction',
    'Summary'
  ];
  sheetNames.forEach(name => {
    let sheet = spreadsheet.getSheetByName(name);
    if (!sheet) {
      sheet = spreadsheet.insertSheet(name);
      setupSheetHeaders(sheet, name);
    }
  });
}

// ฟังก์ชันสร้างหัวตาราง
function setupSheetHeaders(sheet, sheetName) {
  let headers = [];
  switch(sheetName) {
    case 'StudentData':
      headers = ['วันที่บันทึก', 'เวลา', 'ชื่อ-นามสกุล', 'เลขที่', 'ชั้น', 'วันที่ประเมิน'];
      break;
    case 'VolleyballSkills':
      headers = ['วันที่บันทึก', 'ชื่อ-นามสกุล', 'การรับลูกบอล', 'การส่งลูกบอล', 'การตบลูกบอล', 'การเสิร์ฟ', 'คะแนนรวม'];
      break;
    case 'PhysicalFitness':
      headers = ['วันที่บันทึก', 'ชื่อ-นามสกุล', 'ความแข็งแรง', 'ความอดทน', 'ความยืดหยุ่น', 'ความเร็ว'];
      break;
    case 'Behavior':
      headers = ['วันที่บันทึก', 'ชื่อ-นามสกุล', 'วินัย', 'ความรับผิดชอบ', 'การทำงานเป็นทีม', 'ความมุ่งมั่น', 'ความเป็นผู้นำ', 'กีฬาจิตใจ'];
      break;
    case 'Satisfaction':
      headers = ['วันที่บันทึก', 'ชื่อ-นามสกุล', 'นักเรียน', 'ผู้ปกครอง', 'ชุมชน'];
      break;
    case 'Summary':
      headers = ['วันที่บันทึก', 'จำนวนนักเรียน', 'คะแนนทักษะเฉลี่ย', 'สมรรถภาพเฉลี่ย', 'พฤติกรรมเฉลี่ย'];
      break;
  }
  if (headers.length > 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    const headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setBackground('#4285f4');
    headerRange.setFontColor('white');
    headerRange.setFontWeight('bold');
    headerRange.setHorizontalAlignment('center');
  }
}

// ฟังก์ชันบันทึกข้อมูลนักเรียน
function saveStudentData(spreadsheet, student) {
  const sheet = spreadsheet.getSheetByName('StudentData');
  const now = new Date();
  const rowData = [
    Utilities.formatDate(now, Session.getScriptTimeZone(), 'dd/MM/yyyy'),
    Utilities.formatDate(now, Session.getScriptTimeZone(), 'HH:mm:ss'),
    student.name || '',
    student.studentId || '',
    student.class || '',
    student.assessmentDate || ''
  ];
  sheet.appendRow(rowData);
}

// ฟังก์ชันบันทึกทักษะวอลเลย์บอล
function saveSkillData(spreadsheet, student) {
  const sheet = spreadsheet.getSheetByName('VolleyballSkills');
  const now = new Date();
  const skills = student.skills || {};
  const rowData = [
    Utilities.formatDate(now, Session.getScriptTimeZone(), 'dd/MM/yyyy'),
    student.name || '',
    skills.receive || 0,
    skills.set || 0,
    skills.spike || 0,
    skills.serve || 0,
    skills.total || 0
  ];
  sheet.appendRow(rowData);
}

// ฟังก์ชันบันทึกสมรรถภาพทางกาย
function savePhysicalData(spreadsheet, student) {
  const sheet = spreadsheet.getSheetByName('PhysicalFitness');
  const now = new Date();
  const physical = student.physical || {};
  const rowData = [
    Utilities.formatDate(now, Session.getScriptTimeZone(), 'dd/MM/yyyy'),
    student.name || '',
    physical.strength || '',
    physical.endurance || '',
    physical.flexibility || '',
    physical.speed || ''
  ];
  sheet.appendRow(rowData);
}

// ฟังก์ชันบันทึกพฤติกรรม
function saveBehaviorData(spreadsheet, student) {
  const sheet = spreadsheet.getSheetByName('Behavior');
  const now = new Date();
  const behavior = student.behavior || {};
  const rowData = [
    Utilities.formatDate(now, Session.getScriptTimeZone(), 'dd/MM/yyyy'),
    student.name || '',
    behavior.discipline || '',
    behavior.responsibility || '',
    behavior.teamwork || '',
    behavior.determination || '',
    behavior.leadership || '',
    behavior.sportsmanship || ''
  ];
  sheet.appendRow(rowData);
}

// ฟังก์ชันบันทึกความพึงพอใจ
function saveSatisfactionData(spreadsheet, student) {
  const sheet = spreadsheet.getSheetByName('Satisfaction');
  const now = new Date();
  const satisfaction = student.satisfaction || {};
  const rowData = [
    Utilities.formatDate(now, Session.getScriptTimeZone(), 'dd/MM/yyyy'),
    student.name || '',
    satisfaction.student || '',
    satisfaction.parent || '',
    satisfaction.community || ''
  ];
  sheet.appendRow(rowData);
}

// ฟังก์ชันบันทึกข้อมูลสรุป
function saveSummaryData(spreadsheet, summary) {
  const sheet = spreadsheet.getSheetByName('Summary');
  const now = new Date();
  const rowData = [
    Utilities.formatDate(now, Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm:ss'),
    summary.totalStudents || 0,
    summary.avgSkillScore || 0,
    summary.avgPhysicalScore || 0,
    summary.avgBehaviorScore || 0
  ];
  sheet.appendRow(rowData);
}

// ฟังก์ชันสำหรับส่งเกณฑ์การประเมิน
function getEvaluationCriteria() {
  const criteria = {
    ทักษะวอลเลย์บอล: [
      { level: 'ดีมาก', score: '18-20 คะแนน', description: 'สามารถปฏิบัติได้อย่างถูกต้อง แม่นยำ และมีประสิทธิภาพสูง' },
      { level: 'ดี', score: '15-17 คะแนน', description: 'สามารถปฏิบัติได้อย่างถูกต้องและมีประสิทธิภาพ' },
      { level: 'พอใช้', score: '12-14 คะแนน', description: 'สามารถปฏิบัติได้แต่ยังขาดความถูกต้องและประสิทธิภาพ' },
      { level: 'ปรับปรุง', score: '< 12 คะแนน', description: 'ไม่สามารถปฏิบัติได้ หรือปฏิบัติได้แต่ผิดพลาด' }
    ],
    สมรรถภาพทางกาย: [
      { level: '5', description: 'ดีเยี่ยม (Excellent)' },
      { level: '4', description: 'ดีมาก (Very Good)' },
      { level: '3', description: 'ดี (Good)' },
      { level: '2', description: 'พอใช้ (Fair)' },
      { level: '1', description: 'ต้องปรับปรุง (Needs Improvement)' }
    ],
    พฤติกรรม: [
      { level: '5', description: 'ดีเยี่ยม (Excellent)' },
      { level: '4', description: 'ดีมาก (Very Good)' },
      { level: '3', description: 'ดี (Good)' },
      { level: '2', description: 'พอใช้ (Fair)' },
      { level: '1', description: 'ต้องปรับปรุง (Needs Improvement)' }
    ],
    ความพึงพอใจ: [
      { level: '5', description: 'พึงพอใจมากที่สุด (Completely Satisfied)' },
      { level: '4', description: 'พึงพอใจมาก (Very Satisfied)' },
      { level: '3', description: 'พึงพอใจปานกลาง (Moderately Satisfied)' },
      { level: '2', description: 'พอใจน้อย (Slightly Satisfied)' },
      { level: '1', description: 'ไม่พึงพอใจ (Not Satisfied)' }
    ]
  };
  return criteria;
}