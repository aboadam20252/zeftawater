/**
 * 0. CONSTANTS & CONFIG
 */
var SHEETS = {
  EMPLOYEES: 'Employees',
  LEAVECREDITS: 'LeaveCredits',
  LEAVERECORDS: 'LeaveRecords',
  ASSIGNMENTS: 'Assignments',
  HOLIDAYS: 'Holidays',
  SYSTEMCONFIG: 'SystemConfig'
};

var COL = {
  EMP: { CODE: 0, USERNAME: 1, PASS: 2, TYPE: 3, NAME: 4, EMAIL: 5, PROFILE: 6, TOKEN: 7, LASTLOGIN: 8, DEVICE: 9, PHONE: 10, FORCE_PASS: 11 },
  CRED: { CODE: 0, NAME: 1, ORD_SHARE: 2, CAS_SHARE: 3, USED_ORD: 4, USED_PERM: 5, USED_DELAY: 6, AVAIL_ORD: 7, USED_CAS: 8, AVAIL_CAS: 9, SICK: 10, MISSIONS: 11, UNPAID: 12, COMP: 13 },
  REC: { CODE: 0, NAME: 1, CAT: 2, FDATE: 3, TDATE: 4, DAYS: 5, MULT: 6, STATUS: 7, REM: 8, RDATE: 9 },
  ASSIGN: { CODE: 0, NAME: 1, DETAILS: 2, ALLOW: 3, DATE: 4 }
};

var LEAVE_TYPES = ['اعتياديه','عارضه','تأخير','اذن ربع يوم','اذن نصف يوم','ماموريه','مرضى','بدون رصيد'];
var STATUSES = ['RECORDED', 'PENDING', 'APPROVED', 'DISAPPROVED'];

function sha256(str) {
  var digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, str, Utilities.Charset.UTF_8);
  return digest.map(function(b) { return ('0' + (b & 0xFF).toString(16)).slice(-2); }).join('');
}

function isAlreadyHashed(pass) {
  return typeof pass === 'string' && /^[a-f0-9]{64}$/i.test(pass);
}

/**
 * 1. CORE & ROUTING
 */
function doGet(e) {
  const template = HtmlService.createTemplateFromFile('index');

  // Magic Link logic: if token found, try auto-login
  if (e.parameter.token) {
    const user = getUserByToken(e.parameter.token);
    if (user) {
      template.autoLoginUser = JSON.stringify(user);
    }
  }

  return template.evaluate()
    .setTitle('نظام A.Eldaby لإدارة الإجازات')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function include(filename) {
  try {
    return HtmlService.createHtmlOutputFromFile(filename).getContent();
  } catch (e) {
    return `<!-- Error including ${filename}: ${e.message} -->`;
  }
}

/**
 * 2. AUTHENTICATION & MAGIC LINKS
 */
function authenticate(usernameOrCode, password, deviceInfo) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.EMPLOYEES);
  if (!sheet) return { success: false, message: 'Sheet Employees missing' };
  const data = sheet.getDataRange().getValues();
  var hashedInput = sha256(password.toString());

  for (let i = 1; i < data.length; i++) {
    const code = data[i][COL.EMP.CODE].toString();
    const user = data[i][COL.EMP.USERNAME].toString();
    var storedPass = data[i][COL.EMP.PASS].toString();

    if (code === usernameOrCode.toString() || user === usernameOrCode.toString()) {
      // التحقق من كلمة المرور (hash أو نص قديم للتوافق)
      var passMatch;
      if (isAlreadyHashed(storedPass)) {
        passMatch = (storedPass === hashedInput);
      } else {
        passMatch = (storedPass === password.toString());
        // ترقية تلقائية: تخزين hash إذا كان لا يزال نصاً
        if (passMatch) {
          sheet.getRange(i + 1, COL.EMP.PASS + 1).setValue(hashedInput);
        }
      }

      if (passMatch) {
        const now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");
        sheet.getRange(i + 1, COL.EMP.LASTLOGIN + 1).setValue(now);
        if (deviceInfo) sheet.getRange(i + 1, COL.EMP.DEVICE + 1).setValue(deviceInfo);

        return {
          success: true,
          empCode: code,
          username: user,
          type: data[i][COL.EMP.TYPE],
          name: data[i][COL.EMP.NAME],
          email: data[i][COL.EMP.EMAIL],
          profileUrl: data[i][COL.EMP.PROFILE] || "",
          forcePass: data[i][COL.EMP.FORCE_PASS] === true || data[i][COL.EMP.FORCE_PASS] === 'TRUE' || data[i][COL.EMP.FORCE_PASS] === 'true'
        };
      }
    }
  }
  return { success: false, message: 'بيانات الدخول غير صحيحة' };
}

function getUserByToken(token, deviceInfo) {
  if (!token) return null;
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.EMPLOYEES);
  if (!sheet) return null;
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][COL.EMP.TOKEN] && data[i][COL.EMP.TOKEN].toString() === token.toString()) {
      const now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");
      sheet.getRange(i + 1, COL.EMP.LASTLOGIN + 1).setValue(now);
      if (deviceInfo) sheet.getRange(i + 1, COL.EMP.DEVICE + 1).setValue(deviceInfo);

      return {
        success: true,
        empCode: data[i][COL.EMP.CODE].toString(),
        username: data[i][COL.EMP.USERNAME].toString(),
        type: data[i][COL.EMP.TYPE],
        name: data[i][COL.EMP.NAME],
        email: data[i][COL.EMP.EMAIL],
        profileUrl: data[i][COL.EMP.PROFILE] || ""
      };
    }
  }
  return null;
}

function getMagicLink(empCode) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.EMPLOYEES);
  if (!sheet) return { success: false, message: 'Sheet Employees missing' };
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][COL.EMP.CODE].toString() === empCode.toString()) {
      token = data[i][COL.EMP.TOKEN];
      if (!token) {
        token = Utilities.getUuid();
        // Ensure sheet has enough columns
        if (sheet.getLastColumn() < 8) {
          sheet.getRange(1, 8).setValue('Token');
        }
        sheet.getRange(i + 1, 8).setValue(token);
      }
      break;
    }
  }

  if (!token) return null;
  const scriptUrl = ScriptApp.getService().getUrl();
  return `${scriptUrl}?token=${token}`;
}

/**
 * 3. USER MANAGEMENT
 */
function getEmployeesList() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.EMPLOYEES);
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  const emps = [];
  for (let i = 1; i < data.length; i++) {
    emps.push({
      empCode: data[i][COL.EMP.CODE].toString(),
      username: data[i][COL.EMP.USERNAME],
      type: data[i][COL.EMP.TYPE],
      name: data[i][COL.EMP.NAME],
      email: data[i][COL.EMP.EMAIL],
      profileUrl: data[i][COL.EMP.PROFILE] || "",
      lastLogin: data[i][COL.EMP.LASTLOGIN] ? Utilities.formatDate(new Date(data[i][COL.EMP.LASTLOGIN]), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm") : "لم يدخل بعد",
      deviceInfo: data[i][COL.EMP.DEVICE] || "غير متوفر",
      phone: data[i][COL.EMP.PHONE] || "",
      forcePass: data[i][COL.EMP.FORCE_PASS] === true || data[i][COL.EMP.FORCE_PASS] === 'TRUE' || data[i][COL.EMP.FORCE_PASS] === 'true',
      rowIndex: i
    });
  }
  return emps;
}

function getAdminsList() {
  return getEmployeesList().filter(e => e.type === 'Admin').map(e => ({
    empCode: e.empCode,
    name: e.name,
    profileUrl: e.profileUrl
  }));
}

function getUserProfile(code) {
  if (!code) return null;
  const emps = getEmployeesList();
  return emps.find(e => e.empCode === code.toString()) || null;
}

function addUser(username, password, type, name, email, profileUrl, empCode, phone) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.EMPLOYEES);
  if (!sheet) return { success: false, message: 'Sheet Employees missing' };
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][COL.EMP.CODE].toString() === empCode.toString()) return { success: false, message: 'كود الموظف موجود بالفعل' };
    if (data[i][COL.EMP.USERNAME].toString() === username) return { success: false, message: 'اسم المستخدم موجود بالفعل' };
  }
  var hashedPass = sha256("123456");
  sheet.appendRow([empCode, username, hashedPass, type, name, email, profileUrl || "", "", "", "", phone || "", true]);
  return { success: true };
}

function updateUser(rowIndex, username, password, type, name, email, profileUrl, empCode, phone) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.EMPLOYEES);
  if (!sheet) return { success: false, message: 'Sheet Employees missing' };
  const r = rowIndex + 1;
  sheet.getRange(r, COL.EMP.CODE + 1).setValue(empCode);
  sheet.getRange(r, COL.EMP.USERNAME + 1).setValue(username);
  if (password) sheet.getRange(r, COL.EMP.PASS + 1).setValue(sha256(password.toString()));
  sheet.getRange(r, COL.EMP.TYPE + 1).setValue(type);
  sheet.getRange(r, COL.EMP.NAME + 1).setValue(name);
  sheet.getRange(r, COL.EMP.EMAIL + 1).setValue(email);
  if (profileUrl !== undefined) sheet.getRange(r, COL.EMP.PROFILE + 1).setValue(profileUrl);
  sheet.getRange(r, COL.EMP.PHONE + 1).setValue(phone || "");
  return { success: true };
}

function updateUserProfile(code, name, email, password) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.EMPLOYEES);
  if (!sheet) return { success: false, message: 'Sheet Employees missing' };
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][COL.EMP.CODE].toString() === code.toString()) {
      sheet.getRange(i + 1, COL.EMP.NAME + 1).setValue(name);
      sheet.getRange(i + 1, COL.EMP.EMAIL + 1).setValue(email);
      if (password) sheet.getRange(i + 1, COL.EMP.PASS + 1).setValue(sha256(password.toString()));
      return { success: true };
    }
  }
  return { success: false, message: 'الموظف غير موجود' };
}

function deleteUser(rowIndex) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Employees');
  if (sheet) sheet.deleteRow(rowIndex + 1);
  return { success: true };
}

function searchUsers(term) {
  const emps = getEmployeesList();
  if (!term) return emps;
  const lower = term.toLowerCase();
  return emps.filter(e => e.empCode.includes(term) || e.name.toLowerCase().includes(lower) || e.username.toLowerCase().includes(lower));
}

function changePassword(code, oldP, newP) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.EMPLOYEES);
  if (!sheet) return { success: false, message: 'Sheet Employees missing' };
  const data = sheet.getDataRange().getValues();
  var hashedOld = sha256(oldP.toString());
  for (let i = 1; i < data.length; i++) {
    const dbCode = data[i][COL.EMP.CODE].toString();
    const dbUser = data[i][COL.EMP.USERNAME].toString();
    const dbPass = data[i][COL.EMP.PASS].toString();

    if (dbCode === code.toString() || dbUser === code.toString()) {
      var match;
      if (isAlreadyHashed(dbPass)) {
        match = (dbPass === hashedOld);
      } else {
        match = (dbPass === oldP.toString());
      }
      if (match) {
        sheet.getRange(i + 1, COL.EMP.PASS + 1).setValue(sha256(newP.toString()));
        sheet.getRange(i + 1, COL.EMP.FORCE_PASS + 1).setValue(false);
        return { success: true };
      }
      return { success: false, message: 'الباسورد الحالي خطأ' };
    }
  }
  return { success: false, message: 'المستخدم غير موجود' };
}

function resetAllPasswords() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.EMPLOYEES);
  if (!sheet) return { success: false, message: 'Sheet Employees missing' };
  const data = sheet.getDataRange().getValues();
  var hashed = sha256("123456");
  for (let i = 1; i < data.length; i++) {
    sheet.getRange(i + 1, COL.EMP.PASS + 1).setValue(hashed);
    sheet.getRange(i + 1, COL.EMP.FORCE_PASS + 1).setValue(true);
  }
  return { success: true, count: data.length - 1 };
}

/**
 * 4. LEAVE CREDITS MANAGEMENT
 */
function getOrCreateLeaveCreditsSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName('LeaveCredits');
  if (!s) {
    s = ss.insertSheet('LeaveCredits');
    s.appendRow([
      'Employee Code',
      'Employee Name',
      'Yearly Share Ord',
      'Yearly Share Cas',
      'Used Ord',
      'Used Permits',
      'Used Delays',
      'Available Ord',
      'Used Cas',
      'Available Cas',
      'Sick Leaves',
      'Missions',
      'Unpaid',
      'Compensatory Credit'
    ]);
  }
  return s;
}

function getLeaveCredits(code) {
  const sheet = getOrCreateLeaveCreditsSheet();
  const data = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (data[i][0].toString() === code.toString()) {
      return {
        initialOrdinary: Number(data[i][2]) || 0,
        initialCasual: Number(data[i][3]) || 0,
        ordinary: Number(data[i][7]) || 0, // Available Ord
        casual: Number(data[i][9]) || 0,   // Available Cas
        usedOrdinary: Number(data[i][4]) || 0,
        usedPermits: Number(data[i][5]) || 0,
        delay: Number(data[i][6]) || 0,
        sick: Number(data[i][10]) || 0,
        missions: Number(data[i][11]) || 0,
        unpaid: Number(data[i][12]) || 0,
        compensatory: Number(data[i][13]) || 0
      };
    }
  }

  return { initialOrdinary: 0, initialCasual: 0, ordinary: 0, casual: 0, usedOrdinary: 0, usedPermits: 0, delay: 0, sick: 0, missions: 0, unpaid: 0, compensatory: 0 };
}

// تم إلغاء الخصم/الاسترداد اليدوي - المعادلات في الشيت تتولى ذلك تلقائياً

function getAllLeaveCredits() {
  const sheet = getOrCreateLeaveCreditsSheet();
  const data = sheet.getDataRange().getValues();
  const list = [];
  for (let i = 1; i < data.length; i++) {
    list.push({
      empCode: data[i][0].toString(),
      name: data[i][1],
      initialOrd: Number(data[i][2]) || 0,
      initialCas: Number(data[i][3]) || 0,
      usedOrd: Number(data[i][4]) || 0,
      permits: Number(data[i][5]) || 0,
      delay: Number(data[i][6]) || 0,
      ordinary: Number(data[i][7]) || 0, // Available
      usedCas: Number(data[i][8]) || 0,
      casual: Number(data[i][9]) || 0,   // Available
      sick: Number(data[i][10]) || 0,
      missions: Number(data[i][11]) || 0,
      unpaid: Number(data[i][12]) || 0,
      compensatory: Number(data[i][13]) || 0,
      rowIndex: i
    });
  }
  return list;
}

function addOrUpdateLeaveCredits(nameOrCode, ordinary, casual) {
  const sheet = getOrCreateLeaveCreditsSheet();
  const emps = getEmployeesList();
  const emp = emps.find(e => e.empCode === nameOrCode.toString() || e.name === nameOrCode);
  if (!emp) return { success: false, message: "الموظف غير موجود" };

  const code = emp.empCode;
  const name = emp.name;
  const data = sheet.getDataRange().getValues();

  // تعريف المعادلات الذكية
  const usedOrdF = `=SUMIFS('LeaveRecords'!F:F, 'LeaveRecords'!A:A, AROW, 'LeaveRecords'!H:H, "<>DISAPPROVED", 'LeaveRecords'!C:C, "اعتياديه")`;
  const usedPermitsF = `=SUMIFS('LeaveRecords'!F:F, 'LeaveRecords'!A:A, AROW, 'LeaveRecords'!H:H, "<>DISAPPROVED", 'LeaveRecords'!C:C, "*اذن*")`;
  const usedDelaysF = `=SUMIFS('LeaveRecords'!F:F, 'LeaveRecords'!A:A, AROW, 'LeaveRecords'!H:H, "<>DISAPPROVED", 'LeaveRecords'!C:C, "تأخير")`;
  const availOrdF = `=CROW - EROW - FROW - GROW`;
  const usedCasF = `=SUMIFS('LeaveRecords'!F:F, 'LeaveRecords'!A:A, AROW, 'LeaveRecords'!H:H, "<>DISAPPROVED", 'LeaveRecords'!C:C, "عارضه")`;
  const availCasF = `=DROW - IROW`;
  const sickF = `=SUMIFS('LeaveRecords'!F:F, 'LeaveRecords'!A:A, AROW, 'LeaveRecords'!H:H, "<>DISAPPROVED", 'LeaveRecords'!C:C, "مرضى")`;
  const missionsF = `=SUMIFS('LeaveRecords'!F:F, 'LeaveRecords'!A:A, AROW, 'LeaveRecords'!H:H, "<>DISAPPROVED", 'LeaveRecords'!C:C, "ماموريه")`;
  const unpaidF = `=SUMIFS('LeaveRecords'!F:F, 'LeaveRecords'!A:A, AROW, 'LeaveRecords'!H:H, "<>DISAPPROVED", 'LeaveRecords'!C:C, "بدون رصيد")`;
  const compensatoryF = `=SUMIFS('Assignments'!D:D, 'Assignments'!A:A, AROW, 'Assignments'!E:E, "")`;

  for (let i = 1; i < data.length; i++) {
    if (data[i][0].toString() === code.toString()) {
      const row = i + 1;
      sheet.getRange(row, 2).setValue(name);

      // تحديث النصيب السنوي فقط إذا تم تمرير قيم جديدة (حماية للبيانات اليدوية)
      if (ordinary !== undefined && ordinary !== null && ordinary !== "") {
        sheet.getRange(row, 3).setValue(ordinary);
      }
      if (casual !== undefined && casual !== null && casual !== "") {
        sheet.getRange(row, 4).setValue(casual);
      }

      const formulas = [[usedOrdF, usedPermitsF, usedDelaysF, availOrdF, usedCasF, availCasF, sickF, missionsF, unpaidF, compensatoryF]];
      const replacedFormulas = formulas.map(r => r.map(f => f.replace(/ROW/g, row)));
      sheet.getRange(row, 5, 1, 10).setFormulas(replacedFormulas);
      return { success: true };
    }
  }

  // موظف جديد: نستخدم القيم الممررة أو الافتراضية
  const finalOrd = (ordinary !== undefined && ordinary !== null && ordinary !== "") ? ordinary : 21;
  const finalCas = (casual !== undefined && casual !== null && casual !== "") ? casual : 7;

  const newRow = sheet.getLastRow() + 1;
  sheet.appendRow([code, name, finalOrd, finalCas, "", "", "", "", "", "", "", "", "", ""]);
  const formulas = [[usedOrdF, usedPermitsF, usedDelaysF, availOrdF, usedCasF, availCasF, sickF, missionsF, unpaidF, compensatoryF]];
  const replacedFormulas = formulas.map(r => r.map(f => f.replace(/ROW/g, newRow)));
  sheet.getRange(newRow, 5, 1, 10).setFormulas(replacedFormulas);
  return { success: true };
}

/**
 * دالة لمزامنة شيت الأرصدة مع قائمة الموظفين الحالية
 */
function syncLeaveCreditsWithEmployees() {
  const emps = getEmployeesList();
  const sheet = getOrCreateLeaveCreditsSheet();
  const data = sheet.getDataRange().getValues();
  const existingCodes = data.map(r => r[0].toString());

  emps.forEach(emp => {
    if (!existingCodes.includes(emp.empCode)) {
      // إضافة موظف جديد بأرصدة افتراضية (مثلاً 21 و 7)
      addOrUpdateLeaveCredits(emp.empCode, 21, 7);
    }
  });
  return "تمت المزامنة بنجاح!";
}

function updateLeaveCredits(rowIndex, name, ordinary, casual, code) {
  return addOrUpdateLeaveCredits(code || name, ordinary, casual);
}

function deleteLeaveCredits(rowIndex) {
  const sheet = getOrCreateLeaveCreditsSheet();
  sheet.deleteRow(rowIndex + 1);
  return { success: true };
}
function addLeaveRecord(code, cat, fromDate, tillDate, rem) {
  const mult = getLeaveDeductionDays(cat);
  const rawDays = calculateLeaveDays(fromDate, tillDate, cat);
  const finalDays = rawDays * mult;

  // نتحقق من الرصيد المتبقي المكتوب في الشيت حالياً
  const creds = getLeaveCredits(code);
  if ((cat === 'اعتياديه' || mult < 1) && creds.ordinary < finalDays) return { success: false, message: "رصيد اعتيادية غير كافٍ" };
  if (cat === 'عارضه' && creds.casual < finalDays) return { success: false, message: "رصيد عارضة غير كافٍ" };

  const emp = getUserProfile(code);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('LeaveRecords');
  if (!sheet) {
     sheet = ss.insertSheet('LeaveRecords');
     sheet.appendRow(['Employee Code', 'Employee Name', 'Category', 'From Date', 'Till Date', 'Days', 'Multiplier', 'Status', 'Remarks', 'Record Date']);
  }

  const today = formatDateYMD(new Date());
  sheet.appendRow([code, emp ? emp.name : "", cat, fromDate, tillDate || fromDate, finalDays, mult, 'RECORDED', rem, today]);
  
  return { success: true };
}

function editLeaveRecord(rowIndex, code, cat, fromDate, tillDate, rem) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('LeaveRecords');
  if (!sheet) return { success: false };
  const data = sheet.getDataRange().getValues();
  const old = data[rowIndex];
  if (!old) return { success: false, message: 'السجل غير موجود' };

  const newMult = getLeaveDeductionDays(cat);
  const newRawDays = calculateLeaveDays(fromDate, tillDate, cat);
  const newFinalDays = newRawDays * newMult;

  // التحقق من الرصيد المتاح (المعادلات ستتحدث تلقائياً بعد الحفظ)
  const emp = getUserProfile(code);
  const r = rowIndex + 1;
  sheet.getRange(r, 1).setValue(code);
  sheet.getRange(r, 2).setValue(emp ? emp.name : "");
  sheet.getRange(r, 3).setValue(cat);
  sheet.getRange(r, 4).setValue(fromDate);
  sheet.getRange(r, 5).setValue(tillDate || fromDate);
  sheet.getRange(r, 6).setValue(newFinalDays);
  sheet.getRange(r, 7).setValue(newMult);
  sheet.getRange(r, 9).setValue(rem);
  return { success: true };
}

function deleteLeaveRecord(rowIndex) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('LeaveRecords');
  if (!sheet) return { success: false };
  sheet.deleteRow(rowIndex + 1);
  return { success: true };
}

function getAllLeaveRecords(codeFilter, term) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('LeaveRecords');
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  const list = [];
  const searchLower = term ? term.toLowerCase() : "";
  for (let i = 1; i < data.length; i++) {
    const code = data[i][0].toString();
    if ((codeFilter === 'ALL' || code === codeFilter.toString()) && (!searchLower || data[i].join(' ').toLowerCase().includes(searchLower))) {
      list.push({
        index: i,
        empCode: code,
        empName: data[i][1] || "غير معروف",
        category: data[i][2],
        fromDate: formatDateYMD(data[i][3]),
        tillDate: formatDateYMD(data[i][4]),
        days: data[i][5],
        multiplier: data[i][6],
        status: data[i][7],
        remarks: data[i][8],
        createdAt: formatDateYMD(data[i][9])
      });
    }
  }
  return list;
}

function getLeaveRecord(rowIndex) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('LeaveRecords');
  if (!sheet) return null;
  const data = sheet.getDataRange().getValues();
  const row = data[rowIndex];
  if (!row) return null;
  return {
    empCode: row[0].toString(),
    empName: row[1],
    category: row[2],
    fromDate: formatDateYMD(row[3]),
    tillDate: formatDateYMD(row[4]),
    days: row[5],
    status: row[7],
    remarks: row[8],
    createdAt: formatDateYMD(row[9])
  };
}

function updateLeaveStatus(rowIndex, status) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('LeaveRecords');
  if (!sheet) return { success: false };

  // نحدث الحالة فقط، والمعادلات في شيت LeaveCredits ستتولى الباقي تلقائياً
  sheet.getRange(rowIndex + 1, 8).setValue(status);
  return { success: true };
}

/**
 * 6. STATISTICS & REPORTS
 */
function getLeaveStatistics(code, year, month) {
  const creds = getLeaveCredits(code);

  // إذا لم يكن هناك فلترة للسنة أو الشهر، نأخذ البيانات المباشرة من الشيت
  if (!year && !month) {
    return {
      'RemainingOrdinary': creds.ordinary,
      'RemainingCasual': creds.casual,
      'مرضى': creds.sick,
      'بدل_راحه': creds.compensatory,
      'ماموريه': creds.missions,
      'بدون_رصيد': creds.unpaid
    };
  }

  // إذا كان هناك فلترة، نضطر للحساب اليدوي من السجلات لتلك الفترة المحددة
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('LeaveRecords');
  if (!sheet) return {};
  const data = sheet.getDataRange().getValues();
  const stats = { 'مرضى': 0, 'ماموريه': 0, 'بدون رصيد': 0 };

  for (let i = 1; i < data.length; i++) {
    // كود الموظف + فلترة المرفوضين
    if (data[i][0].toString() === code.toString() && data[i][7] !== 'DISAPPROVED') {
      const recordDate = new Date(data[i][3]);
      if (isNaN(recordDate.getTime())) continue;

      const recYear = recordDate.getFullYear();
      const recMonth = recordDate.getMonth() + 1;

      if ((!year || year.toString() === recYear.toString()) && (!month || month.toString() === recMonth.toString())) {
        const cat = data[i][2];
        const val = Number(data[i][5]) || 0;
        if (stats.hasOwnProperty(cat)) stats[cat] += val;
      }
    }
  }

  // رصيد التكليفات للفترة المحددة (مستحقة فقط)
  let pendingComp = 0;
  const assSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Assignments');
  if (assSheet) {
    const assData = assSheet.getDataRange().getValues();
    for (let j = 1; j < assData.length; j++) {
      if (assData[j][0].toString() === code.toString() && !assData[j][4]) {
        pendingComp += Number(assData[j][3]) || 0;
      }
    }
  }

  return {
    'RemainingOrdinary': creds.ordinary,
    'RemainingCasual': creds.casual,
    'مرضى': stats['مرضى'],
    'بدل_راحه': pendingComp,
    'ماموريه': stats['ماموريه'],
    'بدون_رصيد': stats['بدون رصيد']
  };
}

function getChartData(code, year) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('LeaveRecords');
  if (!sheet) return { distribution: {}, monthly: Array(12).fill(0) };

  const data = sheet.getDataRange().getValues();
  const distribution = {};
  const monthly = Array(12).fill(0);

  const targetYear = year || new Date().getFullYear();

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const empCode = row[0].toString();
    const cat = row[2];
    const fromDate = new Date(row[3]);
    const days = Number(row[5]) || 0;
    const status = row[7];

    if ((code === 'ALL' || empCode === code.toString()) && status !== 'DISAPPROVED') {
      const recYear = fromDate.getFullYear();

      if (recYear.toString() === targetYear.toString()) {
        distribution[cat] = (distribution[cat] || 0) + days;

        const month = fromDate.getMonth(); // 0-11
        monthly[month] += days;
      }
    }
  }

  return { distribution, monthly };
}

function getStatusCounts(codeFilter) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('LeaveRecords');
  if (!sheet) return {};
  const data = sheet.getDataRange().getValues();
  const counts = {};
  const statuses = getStatusValues();
  statuses.forEach(s => counts[s] = 0);

  for (let i = 1; i < data.length; i++) {
    const code = data[i][0].toString();
    if (codeFilter === 'ALL' || code === codeFilter.toString()) {
      const status = data[i][7];
      if (counts.hasOwnProperty(status)) {
        counts[status]++;
      }
    }
  }
  return counts;
}

function getReportData(idOrName, year, month) {
  let codeFilter = idOrName;

  // If it's a name, find the code
  if (idOrName !== 'ALL') {
    const employees = getEmployeesList();
    const emp = employees.find(e => e.name === idOrName || e.empCode === idOrName.toString());
    if (emp) {
      codeFilter = emp.empCode;
    }
  }

  const allRecords = getAllLeaveRecords(codeFilter, '');
  return allRecords.filter(r => {
    const d = new Date(r.fromDate);
    if (isNaN(d.getTime())) return false;
    const matchYear = !year || d.getFullYear().toString() === year.toString();
    const matchMonth = !month || (d.getMonth() + 1).toString() === month.toString();
    return matchYear && matchMonth;
  });
}

/**
 * 7. ASSIGNMENTS SYSTEM (REPLACES MESSAGES)
 */
function getOrCreateAssignmentsSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName('Assignments');
  if (!s) {
    s = ss.insertSheet('Assignments');
    s.appendRow(['Employee Code', 'Employee Name', 'Details', 'Allowance', 'Date']);
  }
  return s;
}

function addAssignment(code, details, allowance) {
  const emp = getUserProfile(code);
  // نترك الخانة الخامسة فارغة لتعني أن البدل "مستحق"
  getOrCreateAssignmentsSheet().appendRow([code, emp ? emp.name : code, details, allowance, ""]);
  return { success: true };
}

function getAssignments(codeFilter) {
  const sheet = getOrCreateAssignmentsSheet();
  const data = sheet.getDataRange().getValues();
  const list = [];
  for (let i = 1; i < data.length; i++) {
    const code = data[i][0].toString();
    if (codeFilter === 'ALL' || code === codeFilter.toString()) {
      list.push({
        index: i,
        empCode: code,
        empName: data[i][1],
        details: data[i][2],
        allowance: data[i][3],
        date: data[i][4] ? formatDateYMD(data[i][4]) : ""
      });
    }
  }
  return list;
}

function deleteAssignment(index) {
  const sheet = getOrCreateAssignmentsSheet();
  sheet.deleteRow(index + 1);
  return { success: true };
}

function editAssignment(index, code, details, allowance, status) {
  const sheet = getOrCreateAssignmentsSheet();
  const emp = getUserProfile(code);
  const r = index + 1;
  sheet.getRange(r, 1).setValue(code);
  sheet.getRange(r, 2).setValue(emp ? emp.name : code);
  sheet.getRange(r, 3).setValue(details);
  sheet.getRange(r, 4).setValue(allowance);
  sheet.getRange(r, 5).setValue(status);
  return { success: true };
}

/**
 * 8. SYSTEM CONFIGURATION & SETTINGS
 */
function getOrCreateHolidaysSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName('Holidays');
  if (!s) {
    s = ss.insertSheet('Holidays');
    s.appendRow(['Holiday Name', 'Date']);
  }

  // إذا كان الشيت موجوداً ولكنه فارغ أو يحتوي على بيانات قديمة جداً، يمكن تعبئته
  if (s.getLastRow() <= 1) {
    const egyptHolidays = [
      // --- عام 2025 ---
      ['رأس السنة الميلادية', '2025-01-01'],
      ['عيد الميلاد المجيد', '2025-01-07'],
      ['عيد الثورة والشرطة', '2025-01-23'], // مرحل
      ['عيد الفطر المبارك', '2025-03-31'], // تقديري
      ['شم النسيم', '2025-04-21'],
      ['عيد تحرير سيناء', '2025-04-24'], // مرحل
      ['عيد العمال', '2025-05-01'],
      ['عيد الأضحى المبارك', '2025-06-06'], // تقديري
      ['ثورة 30 يونيو', '2025-07-03'], // مرحل
      ['رأس السنة الهجرية', '2025-06-26'], // تقديري
      ['ثورة 23 يوليو', '2025-07-24'], // مرحل
      ['المولد النبوي الشريف', '2025-09-04'], // تقديري
      ['عيد القوات المسلحة', '2025-10-09'], // مرحل

      // --- عام 2026 ---
      ['عيد الميلاد المجيد', '2026-01-07'],
      ['عيد الثورة والشرطة (مرحل)', '2026-01-29'],
      ['عيد تحرير سيناء (مرحل)', '2026-04-30'],
      ['عيد العمال (مرحل)', '2026-05-07'],
      ['شم النسيم', '2026-04-13'],
      ['ثورة 30 يونيو (مرحل)', '2026-07-02'],
      ['ثورة 23 يوليو', '2026-07-23'],
      ['المولد النبوي الشريف', '2026-08-25'],
      ['عيد القوات المسلحة (مرحل)', '2026-10-08'],

      // --- عام 2027 ---
      ['عيد الميلاد المجيد', '2027-01-07'],
      ['عيد الثورة والشرطة (مرحل)', '2027-01-28'],
      ['عيد تحرير سيناء (مرحل)', '2027-04-29'],
      ['عيد العمال (مرحل)', '2027-05-06'],
      ['شم النسيم', '2027-05-03'],
      ['ثورة 30 يونيو (مرحل)', '2027-07-01'],
      ['ثورة 23 يوليو (مرحل)', '2027-07-29'],
      ['المولد النبوي الشريف', '2027-08-15'],
      ['عيد القوات المسلحة (مرحل)', '2027-10-07']
    ];
    s.getRange(2, 1, egyptHolidays.length, 2).setValues(egyptHolidays);
    // ضبط تنسيق عمود التاريخ
    s.getRange(2, 2, egyptHolidays.length, 1).setNumberFormat('yyyy-mm-dd');
  }
  return s;
}

function getSystemSettings() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName('SystemConfig');
  if (!s) {
    s = ss.insertSheet('SystemConfig');
    s.appendRow(['Setting Name', 'Value']);
    s.appendRow(['Weekends', '5,6']); // 5=Friday, 6=Saturday
    s.appendRow(['NewsTicker', '✨ أهلاً بكم في نظام تتبع الإجازات المتطور!']);
  }
  const data = s.getDataRange().getValues();
  const config = {};
  for (let i = 1; i < data.length; i++) {
    config[data[i][0]] = data[i][1];
  }

  // جلب العطلات من الشيت المخصص
  const holidaySheet = getOrCreateHolidaysSheet();
  const hData = holidaySheet.getDataRange().getValues();
  const holidays = [];
  for (let j = 1; j < hData.length; j++) {
    if (hData[j][1]) {
      holidays.push({ name: hData[j][0], date: formatDateYMD(hData[j][1]) });
    }
  }
  config['PublicHolidays'] = JSON.stringify(holidays);

  return config;
}

function updateSystemSettings(config) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('SystemConfig');
  if (!sheet) return { success: false };

  // تحديث الإعدادات العامة
  const data = sheet.getDataRange().getValues();
  for (const key in config) {
    if (key === 'PublicHolidays') continue; // سنعالج العطلات بشكل منفصل
    let found = false;
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === key) {
        sheet.getRange(i + 1, 2).setValue(config[key]);
        found = true;
        break;
      }
    }
    if (!found) sheet.appendRow([key, config[key]]);
  }

  // تحديث العطلات في الشيت المخصص
  if (config.PublicHolidays) {
    const holidaySheet = ss.getSheetByName('Holidays') || getOrCreateHolidaysSheet();
    holidaySheet.clear();
    holidaySheet.appendRow(['Holiday Name', 'Date']);
    const holidays = JSON.parse(config.PublicHolidays);
    holidays.forEach(h => {
      if (h.name && h.date) holidaySheet.appendRow([h.name, h.date]);
    });
  }

  return { success: true };
}

function getCompanyNews() {
  const settings = getSystemSettings();
  const newsText = settings['NewsTicker'] || "";
  return newsText.split('|').map(s => s.trim()).filter(s => s !== "");
}

function getNextHoliday() {
  const holidaySheet = getOrCreateHolidaysSheet();
  const data = holidaySheet.getDataRange().getValues();
  if (data.length <= 1) return null;

  // توقيت اليوم بدون ساعات في التوقيت المحلي للمشروع
  const now = new Date();
  const todayStr = Utilities.formatDate(now, Session.getScriptTimeZone(), "yyyy-MM-dd");

  const futureHolidays = [];
  for (let i = 1; i < data.length; i++) {
    const hName = data[i][0];
    const rawDate = data[i][1];
    if (!hName || !rawDate) continue;

    let hDate;
    if (rawDate instanceof Date) {
      hDate = rawDate;
    } else {
      // محاولة تحويل النص إلى تاريخ
      const parts = rawDate.toString().split(/[-/]/);
      if (parts.length === 3) {
        // نتحمل صيغ yyyy-mm-dd أو dd-mm-yyyy
        if (parts[0].length === 4) {
          hDate = new Date(parts[0], parts[1] - 1, parts[2]);
        } else {
          hDate = new Date(parts[2], parts[1] - 1, parts[0]);
        }
      } else {
        hDate = new Date(rawDate);
      }
    }

    if (!isNaN(hDate.getTime())) {
      const hDateStr = Utilities.formatDate(hDate, Session.getScriptTimeZone(), "yyyy-MM-dd");

      // مقارنة النصوص بصيغة yyyy-mm-dd لضمان دقة اليوم الحالي
      if (hDateStr >= todayStr) {
        futureHolidays.push({
          name: hName,
          date: hDateStr,
          dateObj: hDate
        });
      }
    }
  }

  if (futureHolidays.length === 0) return null;

  // ترتيب من الأقرب للأبعد
  futureHolidays.sort((a, b) => a.dateObj.getTime() - b.dateObj.getTime());

  return {
    name: futureHolidays[0].name,
    date: futureHolidays[0].date
  };
}

/**
 * 9. UTILS & CONSTANTS
 */
function getStatusValues() { return STATUSES; }
function getLeaveMaxDays() { return 999; }
function getLeaveTypes() { return LEAVE_TYPES; }

function getLeaveDeductionDays(c) {
  if (c === 'تأخير' || c === 'اذن ربع يوم') return 0.25;
  if (c === 'اذن نصف يوم') return 0.5;
  return 1;
}

function formatDateYMD(d) {
  if (!d) return "";
  const date = (d instanceof Date) ? d : new Date(d);
  if (isNaN(date.getTime())) return "";
  return Utilities.formatDate(date, Session.getScriptTimeZone(), "yyyy-MM-dd");
}

function calculateLeaveDays(fromDate, tillDate, category) {
  if (!fromDate) return 0;
  const start = new Date(fromDate);
  const end = new Date(tillDate || fromDate);
  if (isNaN(start.getTime()) || isNaN(end.getTime())) return 0;

  // جلب العطلات الأسبوعية من الإعدادات
  const settings = getSystemSettings();
  const weekends = (settings.Weekends || "5,6").split(',').map(Number);

  // جلب العطلات الرسمية
  const holidaySheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Holidays');
  const holidays = [];
  if (holidaySheet) {
    const hData = holidaySheet.getDataRange().getValues();
    for (let i = 1; i < hData.length; i++) {
      if (hData[i][1]) {
        const d = new Date(hData[i][1]);
        if (!isNaN(d.getTime())) {
           // تخزين التاريخ بصيغة YYYY-MM-DD للمقارنة الدقيقة
           holidays.push(Utilities.formatDate(d, Session.getScriptTimeZone(), "yyyy-MM-dd"));
        }
      }
    }
  }

  let count = 0;
  let cur = new Date(start);
  let safety = 0;
  while (cur <= end && safety < 1000) {
    const dayOfWeek = cur.getDay(); // 0=Sunday, ..., 5=Friday, 6=Saturday
    const dateStr = Utilities.formatDate(cur, Session.getScriptTimeZone(), "yyyy-MM-dd");

    const isWeekend = weekends.includes(dayOfWeek);
    const isOfficialHoliday = holidays.includes(dateStr);

    // إذا لم يكن عطلة أسبوعية ولم يكن عطلة رسمية (أو مرحلة)
    if (!isWeekend && !isOfficialHoliday) {
      count++;
    }
    cur.setDate(cur.getDate() + 1);
    safety++;
  }
  return count;
}

/**
 * 10. EXTERNAL INTEGRATIONS (FILE UPLOAD, IMPORT/EXPORT)
 */
function importDataFromCSV(sheetName, csvData) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      if (sheetName === 'Assignments') sheet = getOrCreateAssignmentsSheet();
      else if (sheetName === 'LeaveRecords') {
         sheet = ss.insertSheet('LeaveRecords');
         sheet.appendRow(['Employee Code', 'Employee Name', 'Category', 'From Date', 'Till Date', 'Days', 'Multiplier', 'Status', 'Remarks', 'Record Date']);
      } else return { success: false, message: "Sheet not found" };
    }

    const rows = Utilities.parseCsv(csvData);
    if (rows.length <= 1) return { success: false, message: "No data found in CSV" };

    const dataToImport = rows.slice(1).filter(row => row.join("").trim() !== "");
    if (dataToImport.length === 0) return { success: false, message: "No valid data found" };

    const lastCol = sheet.getLastColumn();
    const paddedData = dataToImport.map(row => {
      const newRow = new Array(lastCol).fill("");
      row.forEach((val, i) => {
        if (i < lastCol) newRow[i] = val;
      });
      return newRow;
    });

    sheet.getRange(sheet.getLastRow() + 1, 1, paddedData.length, lastCol).setValues(paddedData);

    return { success: true, count: paddedData.length };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}


/**
 * 11. INITIALIZATION & SETUP
 */
/**
 * 12. AUTO-AUTOMATION (ON EDIT)
 */
function onEdit(e) {
  const range = e.range;
  const sheet = range.getSheet();
  const sheetName = sheet.getName();
  const startRow = range.getRow();
  const startCol = range.getColumn();
  const numRows = range.getNumRows();
  const numCols = range.getNumColumns();

  if (startRow < 2) return;

  if (sheetName === 'LeaveRecords') {
    // 1. التعامل مع كود الموظف (العمود 1)
    if (startCol === 1) {
      const values = range.getValues();
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const empSheet = ss.getSheetByName('Employees');
      if (!empSheet) return;

      const empData = empSheet.getDataRange().getValues();
      const empMap = {};
      for (let i = 1; i < empData.length; i++) {
        empMap[empData[i][0].toString()] = empData[i][4];
      }

      const nameResults = [];
      const statusUpdates = [];
      const dateUpdates = [];
      const today = new Date();

      const currentStatuses = sheet.getRange(startRow, 8, numRows, 1).getValues();
      const currentDates = sheet.getRange(startRow, 10, numRows, 1).getValues();

      for (let i = 0; i < numRows; i++) {
        const empCode = values[i][0] ? values[i][0].toString() : "";
        const empName = empMap[empCode] || "";
        nameResults.push([empName]);

        let status = currentStatuses[i][0];
        let date = currentDates[i][0];

        if (empName !== "") {
          if (!status) status = 'APPROVED';
          if (!date) date = today;

          // تأكيد وجود الموظف في شيت الأرصدة وتحديث معادلاته
          try {
             addOrUpdateLeaveCredits(empCode, getSystemDefaultOrdinaryShare(empCode), 7);
          } catch(e) { console.error("Sync Credits Error: " + e.message); }
        }
        statusUpdates.push([status]);
        dateUpdates.push([date]);
      }

      sheet.getRange(startRow, 2, numRows, 1).setValues(nameResults);
      sheet.getRange(startRow, 8, numRows, 1).setValues(statusUpdates);
      sheet.getRange(startRow, 10, numRows, 1).setValues(dateUpdates);

      // إضافة قائمة منسدلة للفئة (العمود 3)
      const categories = getLeaveTypes();
      const rule = SpreadsheetApp.newDataValidation().requireValueInList(categories).build();
      sheet.getRange(startRow, 3, numRows, 1).setDataValidation(rule);
    }

    // 2. التعامل مع تغيير الفئة (3) أو التاريخ (4، 5) لحساب الأيام والمخصوم تلقائياً
    const endCol = startCol + numCols - 1;
    if (startCol <= 5 && endCol >= 1) { // توسيع النطاق ليشمل تغيير الكود أيضاً
      try {
        const dateRange = sheet.getRange(startRow, 4, numRows, 2);
        const allData = sheet.getRange(startRow, 1, numRows, 7).getValues();
        const updates = [];
        const tillDateFixes = [];
        let needsTillDateUpdate = false;

        for (let i = 0; i < numRows; i++) {
          const row = allData[i];
          const cat = row[2];
          let fromDate = row[3];
          let tillDate = row[4];

          // تصحيح التواريخ
          if (fromDate && typeof fromDate === 'string') {
            const d = new Date(fromDate);
            if (!isNaN(d.getTime())) fromDate = d;
          }
          if (tillDate && typeof tillDate === 'string') {
            const d = new Date(tillDate);
            if (!isNaN(d.getTime())) tillDate = d;
          }

          // مزامنة تاريخ النهاية مع البداية إذا كان فارغاً
          if (fromDate && !tillDate) {
            tillDate = fromDate;
            tillDateFixes.push([tillDate]);
            needsTillDateUpdate = true;
          } else {
            tillDateFixes.push([tillDate]);
          }

          // الحساب النهائي
          if (cat && fromDate) {
            const rawDays = calculateLeaveDays(fromDate, tillDate || fromDate, cat);
            const mult = getLeaveDeductionDays(cat);
            const finalDays = (rawDays * mult);
            updates.push([finalDays, mult]);
          } else {
            updates.push([row[5], row[6]]);
          }
        }

        // تحديث التنسيق والتواريخ
        dateRange.setNumberFormat('yyyy-mm-dd');
        if (needsTillDateUpdate) {
          sheet.getRange(startRow, 5, numRows, 1).setValues(tillDateFixes);
        }

        // الكتابة الأكيدة في أعمدة الأيام (6) والمعامل (7)
        sheet.getRange(startRow, 6, numRows, 2).setValues(updates);

      } catch (err) {
        console.error("Error in onEdit: " + err.toString());
      }
    }
  }

  // --- دعم شيت التكليفات يدوياً ---
  if (sheetName === 'Assignments') {
    if (startCol === 1) { // عند كتابة كود الموظف
      const values = range.getValues();
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const empSheet = ss.getSheetByName('Employees');
      if (!empSheet) return;

      const empData = empSheet.getDataRange().getValues();
      const empMap = {};
      for (let i = 1; i < empData.length; i++) {
        empMap[empData[i][0].toString()] = empData[i][4];
      }

      const results = [];
      for (let i = 0; i < numRows; i++) {
        const empCode = values[i][0] ? values[i][0].toString() : "";
        const empName = empMap[empCode] || "";

        // جلب الاسم، ترك التفاصيل فارغة، ووضع 1 في البدل تلقائياً
        results.push([empName, "", 1]);

        if (empName !== "") {
          try {
            addOrUpdateLeaveCredits(empCode, null, null);
          } catch(e) {}
        }
      }
      // تحديث الأعمدة 2 و 3 و 4
      sheet.getRange(startRow, 2, numRows, 3).setValues(results);
      // ضبط تنسيق عمود التفاصيل كنص
      sheet.getRange(startRow, 3, numRows, 1).setNumberFormat('@');
    }

    // ضبط تنسيق التاريخ في العمود 5 تلقائياً عند التعديل فيه
    if (startCol <= 5 && (startCol + numCols - 1) >= 5) {
       const dateRange = sheet.getRange(startRow, 5, numRows, 1);
       dateRange.setNumberFormat('yyyy-mm-dd');

       const dateValues = dateRange.getValues();
       const correctedDates = [];
       let needsUpdate = false;
       for(let j=0; j<numRows; j++) {
         let val = dateValues[j][0];
         if (val && typeof val === 'string') {
           const d = new Date(val);
           if (!isNaN(d.getTime())) {
             correctedDates.push([d]);
             needsUpdate = true;
           } else {
             correctedDates.push([val]);
           }
         } else {
           correctedDates.push([val]);
         }
       }
       if (needsUpdate) dateRange.setValues(correctedDates);
    }

    // عند تعديل قيمة البدل (عمود 4) أو حالة الصرف (عمود 5)، نقوم بتحديث الأرصدة
    if (startCol <= 5 && (startCol + numCols - 1) >= 4) {
       const codes = sheet.getRange(startRow, 1, numRows, 1).getValues();
       codes.forEach(r => {
         if (r[0]) {
           try { addOrUpdateLeaveCredits(r[0].toString(), null, null); } catch(e) {}
         }
       });
    }
  }
}

function resetSystemAndLoadSampleData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  // Clear only specific operational sheets, preserving Employees and LeaveCredits
  ['LeaveRecords', 'SystemConfig', 'Messages', 'Settings', 'Assignments', 'Holidays'].forEach(n => {
    const s = ss.getSheetByName(n);
    if (s) {
      if (ss.getSheets().length === 1) ss.insertSheet('Temp_Buffer');
      ss.deleteSheet(s);
    }
  });

  // 1. LeaveRecords Sheet
  const rec = ss.insertSheet('LeaveRecords');
  rec.appendRow(['Employee Code', 'Employee Name', 'Category', 'From Date', 'Till Date', 'Days', 'Multiplier', 'Status', 'Remarks', 'Record Date']);

  // 2. SystemConfig Sheet
  const config = ss.insertSheet('SystemConfig');
  config.appendRow(['Setting Name', 'Value']);
  config.appendRow(['Weekends', '5,6']);
  config.appendRow(['PublicHolidays', '[]']);
  config.appendRow(['NewsTicker', '✨ أهلاً بكم في نظام تتبع الإجازات المتطور!']);

  // 3. Assignments Sheet
  const ass = ss.insertSheet('Assignments');
  ass.appendRow(['Employee Code', 'Employee Name', 'Details', 'Allowance', 'Date']);

  // 4. Holidays Sheet
  const hol = ss.insertSheet('Holidays');
  hol.appendRow(['Holiday Name', 'Date']);
  hol.appendRow(['يوم التأسيس', '2024-02-22']);
  hol.appendRow(['اليوم الوطني', '2024-09-23']);

  // Remove temporary buffer sheet
  const t = ss.getSheetByName('Temp_Buffer');
  if (t) ss.deleteSheet(t);

  return "تمت إعادة ضبط النظام (مع الإبقاء على الموظفين والأرصدة) بنجاح!";
}

/**
 * 13. DATA AUDIT & MAINTENANCE (Granular Tools)
 */

// 1. تدقيق سجلات الإجازات فقط (سريع - يصحح الأسماء والتواريخ والأيام)
function auditLeaveRecordsOnly() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const recordSheet = ss.getSheetByName('LeaveRecords');
  const empSheet = ss.getSheetByName('Employees');
  if (!recordSheet || !empSheet) return "Sheet missing";

  const empData = empSheet.getDataRange().getValues();
  const empMap = {};
  for (let i = 1; i < empData.length; i++) empMap[empData[i][0].toString()] = empData[i][4];

  const data = recordSheet.getDataRange().getValues();
  if (data.length <= 1) return "No records found";

  const headers = data[0];
  const correctedData = [headers];
  let fixCount = 0;
  const today = formatDateYMD(new Date());

  for (let i = 1; i < data.length; i++) {
    let [code, name, cat, from, till, days, mult, status, rem, recDate] = data[i];
    code = code.toString().trim();
    if (!code) continue;

    const correctName = empMap[code] || name;
    if (name !== correctName) { name = correctName; fixCount++; }
    if (from && !till) { till = from; fixCount++; }

    const correctMult = getLeaveDeductionDays(cat);
    const rawDays = calculateLeaveDays(from, till, cat);
    const correctFinalDays = rawDays * correctMult;

    if (mult !== correctMult) { mult = correctMult; fixCount++; }
    if (days !== correctFinalDays) { days = correctFinalDays; fixCount++; }
    if (!status) { status = 'APPROVED'; fixCount++; }
    if (!recDate) { recDate = today; fixCount++; }

    correctedData.push([code, name, cat, from, till, days, mult, status, rem, recDate]);
  }

  recordSheet.getRange(1, 1, correctedData.length, headers.length).setValues(correctedData);
  return `تم تنظيف ${correctedData.length - 1} سجل بنجاح! تم إجراء ${fixCount} تصحيح.`;
}

// دالة جديدة مخصصة فقط لضبط التواريخ وعدد الأيام بشيت الإجازات
function fixOnlyLeaveDatesAndDays() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const recordSheet = ss.getSheetByName('LeaveRecords');
  if (!recordSheet) return "Sheet missing";

  const data = recordSheet.getDataRange().getValues();
  if (data.length <= 1) return "No records found";

  const headers = data[0];
  const correctedData = [headers];
  let fixCount = 0;

  for (let i = 1; i < data.length; i++) {
    let row = data[i];
    let cat = row[2];
    let from = row[3];
    let till = row[4];
    let oldDays = row[5];
    let oldMult = row[6];

    if (!from) {
      correctedData.push(row);
      continue;
    }

    if (!till) till = from;

    const correctMult = getLeaveDeductionDays(cat);
    const rawDays = calculateLeaveDays(from, till, cat);
    const correctFinalDays = rawDays * correctMult;

    const formattedFrom = formatDateYMD(from);
    const formattedTill = formatDateYMD(till);

    if (row[3] !== formattedFrom || row[4] !== formattedTill || oldDays !== correctFinalDays || oldMult !== correctMult) {
      fixCount++;
    }

    row[3] = formattedFrom;
    row[4] = formattedTill;
    row[5] = correctFinalDays;
    row[6] = correctMult;

    correctedData.push(row);
  }

  recordSheet.getRange(1, 1, correctedData.length, headers.length).setValues(correctedData);
  return `اكتمل ضبط التواريخ والأيام! تم تصحيح ${fixCount} سجل.`;
}

// 2. تدقيق التكليفات فقط (سريع - يصحح الأسماء بناءً على الأكواد)
function auditAssignmentsOnly() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const assSheet = ss.getSheetByName('Assignments');
  const empSheet = ss.getSheetByName('Employees');
  if (!assSheet || !empSheet) return "Sheet missing";

  const empData = empSheet.getDataRange().getValues();
  const empMap = {};
  for (let i = 1; i < empData.length; i++) empMap[empData[i][0].toString()] = empData[i][4];

  const data = assSheet.getDataRange().getValues();
  if (data.length <= 1) return "No assignments found";

  const headers = data[0];
  const correctedData = [headers];
  const processedCodes = new Set();
  let fixCount = 0;

  for (let i = 1; i < data.length; i++) {
    let [code, name, details, allowance, date] = data[i];
    code = code.toString().trim();
    if (!code) continue;

    const correctName = empMap[code] || name;
    if (name !== correctName) { name = correctName; fixCount++; }
    correctedData.push([code, name, details, allowance, date]);
    processedCodes.add(code);
  }

  assSheet.getRange(1, 1, correctedData.length, headers.length).setValues(correctedData);

  // مزامنة أرصدة بدل الراحة للأكواد المتأثرة
  processedCodes.forEach(code => {
    try {
      addOrUpdateLeaveCredits(code, null, null);
    } catch(e) {}
  });

  return `تم تنظيف ${correctedData.length - 1} تكليف بنجاح ومزامنة أرصدة بدل الراحة.`;
}

// 3. تحديث كافة معادلات الأرصدة (المحرك الأساسي - يتم استدعاؤه بعد التدقيق)
function syncAllCreditsFormulas() {
  const employees = getEmployeesList();
  const creditSheet = getOrCreateLeaveCreditsSheet();
  const creditData = creditSheet.getDataRange().getValues();
  const creditMap = {};
  for (let i = 1; i < creditData.length; i++) creditMap[creditData[i][0].toString()] = i;

  employees.forEach(emp => {
    const rowIndex = creditMap[emp.empCode];
    let ordShare, casShare;
    if (rowIndex !== undefined) {
      ordShare = creditData[rowIndex][2];
      casShare = creditData[rowIndex][3];
    } else {
      ordShare = getSystemDefaultOrdinaryShare(emp.empCode);
      casShare = 7;
    }
    addOrUpdateLeaveCredits(emp.empCode, ordShare, casShare);
  });
  return `تمت مزامنة أرصدة ${employees.length} موظف بنجاح!`;
}

/**
 * دالة مرجعية للأرصدة الافتراضية بناءً على القائمة المعتمدة
 */
function getSystemDefaultOrdinaryShare(code) {
  const shares = {
    "5958": 45, "6263": 45, "6264": 30,
    "6591": 30, "6809": 30, "6814": 30, "6830": 30, "6831": 30, "7304": 30, "7307": 30, "7323": 30, "7331": 30, "7404": 30, "7808": 30, "7810": 30, "7950": 30, "8402": 30, "9202": 30, "9246": 30, "9299": 30, "9300": 30, "9301": 30, "9302": 30, "9303": 30, "9304": 30, "9305": 30, "9308": 30, "9310": 30, "9313": 30,
    "10113": 24, "10115": 24,
    "10946": 21, "10947": 21, "11711": 21, "12305": 21, "12308": 21, "12607": 21, "12592": 21, "12608": 21, "13845": 21, "14254": 21
  };
  return shares[code.toString()] || 21;
}

/**
 * 14. CENTRAL SYSTEM REBUILD
 */
function rebuildAndSyncSystem() {
  rebuildSystemStructures();
  auditLeaveRecordsOnly();
  auditAssignmentsOnly();
  return syncAllCreditsFormulas();
}

function rebuildSystemStructures() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetsConfig = [
    { name: 'Employees', headers: ['Employee Code', 'Username', 'Password', 'Type', 'Name', 'Email', 'ProfileUrl', 'Token', 'Last Login', 'Device Info', 'Phone', 'ForceChangePass'] },
    { name: 'LeaveCredits', headers: ['Employee Code', 'Employee Name', 'Yearly Share Ord', 'Yearly Share Cas', 'Used Ord', 'Used Permits', 'Used Delays', 'Available Ord', 'Used Cas', 'Available Cas', 'Sick Leaves', 'Missions', 'Unpaid', 'Compensatory Credit'] },
    { name: 'LeaveRecords', headers: ['Employee Code', 'Employee Name', 'Category', 'From Date', 'Till Date', 'Days', 'Multiplier', 'Status', 'Remarks', 'Record Date'] },
    { name: 'Assignments', headers: ['Employee Code', 'Employee Name', 'Details', 'Allowance', 'Date'] },
    { name: 'Holidays', headers: ['Holiday Name', 'Date'] },
    { name: 'SystemConfig', headers: ['Setting Name', 'Value'] }
  ];

  sheetsConfig.forEach(conf => {
    let s = ss.getSheetByName(conf.name);
    if (!s) {
      s = ss.insertSheet(conf.name);
      s.appendRow(conf.headers);
    } else {
      s.getRange(1, 1, 1, conf.headers.length).setValues([conf.headers]);
    }
    s.getRange(1, 1, 1, conf.headers.length).setFontWeight('bold').setBackground('#f3f3f3');
  });
}
