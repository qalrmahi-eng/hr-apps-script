const SPREADSHEET_ID = '1kl4fLsUs9IYKZNOsgkJu1L--ZItMZkydSk5a-PO5C4Y'; // إذا السكربت غير مربوط بالشيت، ضع Spreadsheet ID هنا
const DEFAULT_ROWS = 500;

const APP = {
  name: 'HR System',
  arabicName: 'نظام إدارة الموظفين',
  version: '3.0.0'
};

function doGet(e) {
  return HtmlService
    .createTemplateFromFile('Index')
    .evaluate()
    .setTitle(APP.arabicName)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function getSS_() {
  if (SPREADSHEET_ID) {
    return SpreadsheetApp.openById(SPREADSHEET_ID);
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  if (!ss) {
    throw new Error('لم يتم العثور على Google Sheet. افتح Apps Script من داخل الشيت أو ضع SPREADSHEET_ID.');
  }

  return ss;
}

/*******************************
 * SETUP DATABASE
 *******************************/

function setupDatabase() {
  const ss = getSS_();

  const sheets = [
    {
      name: 'Users',
      color: '#1f4e78',
      headers: [
        'user_id',
        'email',
        'الاسم',
        'الدور',
        'employee_id',
        'team_id',
        'الحالة',
        'pin_optional',
        'ملاحظات'
      ]
    },
    {
      name: 'Employees',
      color: '#17365d',
      headers: [
        'employee_id',
        'اسم الموظف',
        'رقم الهاتف',
        'الحالة',
        'team_id',
        'اسم التيم',
        'الوظيفة',
        'المسؤول المباشر',
        'العنوان / السكن',
        'الإحداثيات',
        'رابط الخريطة',
        'ملاحظات'
      ]
    },
    {
      name: 'Teams',
      color: '#38761d',
      headers: [
        'team_id',
        'اسم التيم',
        'supervisor_employee_id',
        'اسم مسؤول التيم',
        'رقم مسؤول التيم',
        'الحالة',
        'ملاحظات'
      ]
    },
    {
      name: 'Attendance',
      color: '#b45f06',
      headers: [
        'attendance_id',
        'employee_id',
        'اسم الموظف',
        'team_id',
        'اسم التيم',
        'التاريخ',
        'نوع العملية',
        'الوقت',
        'الإحداثيات',
        'رابط الخريطة',
        'الحالة',
        'ملاحظة',
        'created_at',
        'reviewed_by',
        'reviewed_at'
      ]
    },
    {
      name: 'Bonuses',
      color: '#990000',
      headers: [
        'bonus_id',
        'employee_id',
        'اسم الموظف',
        'team_id',
        'اسم التيم',
        'تاريخ الإدخال',
        'اسم المشترك',
        'رقم المشترك',
        'يوزر / كود المشترك',
        'المنطقة',
        'الإحداثيات',
        'رابط الخريطة',
        'قيمة المكافأة المقترحة',
        'قيمة المكافأة المعتمدة',
        'الحالة',
        'المشرف الموافق',
        'تاريخ الموافقة',
        'ملاحظة'
      ]
    },
    {
      name: 'Work_Distribution',
      color: '#674ea7',
      headers: [
        'distribution_id',
        'التاريخ',
        'الفترة',
        'team_id',
        'اسم التيم',
        'مسؤول التيم',
        'منطقة العمل',
        'الإحداثيات',
        'رابط الخريطة',
        'نوع المهمة',
        'الحالة',
        'ملاحظة'
      ]
    },
    {
      name: 'Lists',
      color: '#7f6000',
      headers: [
        'الحالات',
        'الأدوار',
        'الوظائف',
        'أنواع الحضور',
        'حالات الحضور',
        'حالات المكافآت',
        'أنواع المهام',
        'حالات التوزيع',
        'الفترات',
        'المناطق',
        'Daily Review raw_status',
        'Daily Review final_status',
        'Daily Review source',
        'Daily Review approval_status'
      ]
    },
    {
      name: 'Audit_Log',
      color: '#444444',
      headers: [
        'log_id',
        'timestamp',
        'user_email',
        'action',
        'target_sheet',
        'target_id',
        'details'
      ]
    }
  ];

  sheets.forEach(def => ensureSheet_(ss, def.name, def.headers, def.color));
  setupDailyReviewSheet_(ss);

  fillDefaultLists_(ss);
  ensureDailyReviewListValues_(ss);
  createDefaultAdmin_(ss);
  applyDataValidation_(ss);
  applyMapFormulas_(ss);
  applyFormats_(ss);

  SpreadsheetApp.flush();

  logAction('SETUP_DATABASE', 'SYSTEM', 'DATABASE', 'Database sheets were created or updated');

  return {
    success: true,
    message: 'تم إنشاء / تحديث قاعدة البيانات بنجاح'
  };
}

function ensureSheet_(ss, sheetName, headers, color) {
  let sh = ss.getSheetByName(sheetName);

  if (!sh) {
    sh = ss.insertSheet(sheetName);
  }

  const neededCols = headers.length;

  if (sh.getMaxColumns() < neededCols) {
    sh.insertColumnsAfter(sh.getMaxColumns(), neededCols - sh.getMaxColumns());
  }

  if (sh.getMaxRows() < DEFAULT_ROWS + 1) {
    sh.insertRowsAfter(sh.getMaxRows(), DEFAULT_ROWS + 1 - sh.getMaxRows());
  }

  sh.getRange(1, 1, 1, neededCols).setValues([headers]);

  sh.getRange(1, 1, 1, neededCols)
    .setBackground(color)
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');

  sh.setFrozenRows(1);
  sh.setRightToLeft(true);

  if (!sh.getFilter()) {
    sh.getRange(1, 1, DEFAULT_ROWS + 1, neededCols).createFilter();
  }

  sh.autoResizeColumns(1, neededCols);
}

function fillDefaultLists_(ss) {
  const sh = ss.getSheetByName('Lists');

  const defaultData = [
    ['نشط', 'Admin', 'مسؤول تيم', 'حضور', 'مسجل', 'قيد المراجعة', 'تنصيب', 'مخطط', 'صباحي', 'أم الخيل'],
    ['موقوف', 'Supervisor', 'مشرف ميداني', 'انصراف', 'مقبول', 'مقبولة', 'صيانة', 'قيد التنفيذ', 'مسائي', 'المنصور'],
    ['إجازة', 'Employee', 'مروج', '', 'مرفوض', 'مرفوضة', 'جباية', 'مكتمل', 'يومي', 'الكرادة'],
    ['منتهي', '', 'مبيعات', '', '', 'مدفوعة', 'متابعة', 'ملغي', 'أسبوعي', 'حي الجهاد'],
    ['منقول', '', 'مندوب مبيعات', '', '', '', 'كشف', '', '', 'العامرية'],
    ['', '', 'فني تنصيب', '', '', '', 'طارئ', '', '', 'السيدية'],
    ['', '', 'فني صيانة', '', '', '', '', '', '', ''],
    ['', '', 'فني مد وتسليك', '', '', '', '', '', '', ''],
    ['', '', 'فني فايبر', '', '', '', '', '', '', ''],
    ['', '', 'فني لحام فايبر', '', '', '', '', '', '', ''],
    ['', '', 'فني OLT', '', '', '', '', '', '', ''],
    ['', '', 'فني راوترات', '', '', '', '', '', '', ''],
    ['', '', 'فني MikroTik', '', '', '', '', '', '', ''],
    ['', '', 'فني أعمدة', '', '', '', '', '', '', ''],
    ['', '', 'فني كامرات', '', '', '', '', '', '', ''],
    ['', '', 'دعم فني', '', '', '', '', '', '', ''],
    ['', '', 'خدمة زبائن', '', '', '', '', '', '', ''],
    ['', '', 'مبرمج', '', '', '', '', '', '', ''],
    ['', '', 'مطور نظام', '', '', '', '', '', '', ''],
    ['', '', 'مدخل بيانات', '', '', '', '', '', '', ''],
    ['', '', 'مشغل نظام', '', '', '', '', '', '', ''],
    ['', '', 'مراقبة شبكة NOC', '', '', '', '', '', '', ''],
    ['', '', 'مهندس شبكة', '', '', '', '', '', '', ''],
    ['', '', 'مدير شبكة', '', '', '', '', '', '', ''],
    ['', '', 'مسؤول اشتراكات', '', '', '', '', '', '', ''],
    ['', '', 'جباية', '', '', '', '', '', '', ''],
    ['', '', 'محاسب', '', '', '', '', '', '', ''],
    ['', '', 'مخزن', '', '', '', '', '', '', ''],
    ['', '', 'سائق', '', '', '', '', '', '', ''],
    ['', '', 'مندوب ميداني', '', '', '', '', '', '', ''],
    ['', '', 'حفر وتمديد', '', '', '', '', '', '', ''],
    ['', '', 'صيانة أعطال', '', '', '', '', '', '', ''],
    ['', '', 'فحص إشارة', '', '', '', '', '', '', ''],
    ['', '', 'مسؤول مواقع', '', '', '', '', '', '', ''],
    ['', '', 'إداري', '', '', '', '', '', '', '']
  ];

  if (sh.getLastRow() <= 1) {
    sh.getRange(2, 1, defaultData.length, defaultData[0].length).setValues(defaultData);
  }
}

function getDailyReviewHeaders_() {
  return [
    'review_id',
    'date',
    'employee_id',
    'employee_name',
    'team_id',
    'team_name',
    'raw_status',
    'final_status',
    'source',
    'approval_status',
    'note',
    'created_by',
    'created_at',
    'reviewed_by',
    'reviewed_at'
  ];
}

function getDailyReviewRawStatuses_() {
  return [
    'has_attendance',
    'has_leave',
    'no_attendance'
  ];
}

function getDailyReviewFinalStatuses_() {
  return [
    'حاضر',
    'حاضر يدوي',
    'غائب مؤكد',
    'غياب بعذر',
    'غياب بدون عذر',
    'إجازة',
    'مهمة خارجية',
    'استئذان',
    'ملغي'
  ];
}

function getDailyReviewSources_() {
  return [
    'auto_suggested',
    'manual'
  ];
}

function getDailyReviewApprovalStatuses_() {
  return [
    'قيد المراجعة',
    'مؤكد',
    'ملغي'
  ];
}

function setupDailyReviewSheet_(ss) {
  ss = ss || getSS_();
  ensureSheet_(ss, 'Daily_Review', getDailyReviewHeaders_(), '#0f766e');

  const lists = ss.getSheetByName('Lists');

  if (lists) {
    setValidation_(ss, 'Daily_Review', 7, makeListRule_(lists, 11));
    setValidation_(ss, 'Daily_Review', 8, makeListRule_(lists, 12));
    setValidation_(ss, 'Daily_Review', 9, makeListRule_(lists, 13));
    setValidation_(ss, 'Daily_Review', 10, makeListRule_(lists, 14));
  }
}

function ensureDailyReviewListValues_(ss) {
  ensureListValues_(ss, 11, getDailyReviewRawStatuses_());
  ensureListValues_(ss, 12, getDailyReviewFinalStatuses_());
  ensureListValues_(ss, 13, getDailyReviewSources_());
  ensureListValues_(ss, 14, getDailyReviewApprovalStatuses_());
}

function ensureListValues_(ss, columnNumber, values) {
  const sh = ss.getSheetByName('Lists');

  if (!sh) return;

  if (sh.getMaxColumns() < columnNumber) {
    sh.insertColumnsAfter(sh.getMaxColumns(), columnNumber - sh.getMaxColumns());
  }

  const lastRow = Math.max(sh.getLastRow(), 1);
  const existing = lastRow >= 2
    ? sh.getRange(2, columnNumber, lastRow - 1, 1).getDisplayValues()
      .map(row => String(row[0] || '').trim())
      .filter(Boolean)
    : [];
  const existingSet = new Set(existing);
  const missing = values
    .map(value => String(value || '').trim())
    .filter(value => value && !existingSet.has(value));

  if (!missing.length) return;

  const startRow = getFirstEmptyDataRow_(sh, columnNumber);
  sh.getRange(startRow, columnNumber, missing.length, 1).setValues(missing.map(value => [value]));
}

function createDefaultAdmin_(ss) {
  const sh = ss.getSheetByName('Users');

  if (sh.getLastRow() > 1) return;

  const email = Session.getActiveUser().getEmail() || 'ضع_ايميلك_هنا';

  sh.getRange(2, 1, 1, 9).setValues([[
    'U-001',
    email,
    'Admin',
    'Admin',
    '',
    '',
    'نشط',
    '1234',
    'مستخدم مدير تم إنشاؤه تلقائياً'
  ]]);
}

function applyDataValidation_(ss) {
  const lists = ss.getSheetByName('Lists');

  const ruleStatus = makeListRule_(lists, 1);
  const ruleRoles = makeListRule_(lists, 2);
  const ruleJobs = makeListRule_(lists, 3);
  const ruleAttendanceTypes = makeListRule_(lists, 4);
  const ruleAttendanceStatus = makeListRule_(lists, 5);
  const ruleBonusStatus = makeListRule_(lists, 6);
  const ruleTaskTypes = makeListRule_(lists, 7);
  const ruleDistributionStatus = makeListRule_(lists, 8);
  const rulePeriods = makeListRule_(lists, 9);
  const ruleAreas = makeListRule_(lists, 10);
  const ruleDailyReviewRawStatus = makeListRule_(lists, 11);
  const ruleDailyReviewFinalStatus = makeListRule_(lists, 12);
  const ruleDailyReviewSource = makeListRule_(lists, 13);
  const ruleDailyReviewApprovalStatus = makeListRule_(lists, 14);

  setValidation_(ss, 'Users', 4, ruleRoles);
  setValidation_(ss, 'Users', 7, ruleStatus);

  setValidation_(ss, 'Employees', 4, ruleStatus);
  setValidation_(ss, 'Employees', 7, ruleJobs);

  setValidation_(ss, 'Teams', 6, ruleStatus);

  setValidation_(ss, 'Attendance', 7, ruleAttendanceTypes);
  setValidation_(ss, 'Attendance', 11, ruleAttendanceStatus);

  setValidation_(ss, 'Bonuses', 10, ruleAreas);
  setValidation_(ss, 'Bonuses', 15, ruleBonusStatus);

  setValidation_(ss, 'Work_Distribution', 3, rulePeriods);
  setValidation_(ss, 'Work_Distribution', 7, ruleAreas);
  setValidation_(ss, 'Work_Distribution', 10, ruleTaskTypes);
  setValidation_(ss, 'Work_Distribution', 11, ruleDistributionStatus);

  setValidation_(ss, 'Daily_Review', 7, ruleDailyReviewRawStatus);
  setValidation_(ss, 'Daily_Review', 8, ruleDailyReviewFinalStatus);
  setValidation_(ss, 'Daily_Review', 9, ruleDailyReviewSource);
  setValidation_(ss, 'Daily_Review', 10, ruleDailyReviewApprovalStatus);
}

function makeListRule_(listSheet, col) {
  return SpreadsheetApp.newDataValidation()
    .requireValueInRange(listSheet.getRange(2, col, DEFAULT_ROWS, 1), true)
    .setAllowInvalid(false)
    .build();
}

function setValidation_(ss, sheetName, col, rule) {
  const sh = ss.getSheetByName(sheetName);

  if (sh) {
    sh.getRange(2, col, DEFAULT_ROWS, 1).setDataValidation(rule);
  }
}

function applyMapFormulas_(ss) {
  setMapFormula_(ss, 'Employees', 10, 11);
  setMapFormula_(ss, 'Attendance', 9, 10);
  setMapFormula_(ss, 'Bonuses', 11, 12);
  setMapFormula_(ss, 'Work_Distribution', 8, 9);
}

function setMapFormula_(ss, sheetName, coordsCol, mapCol) {
  const sh = ss.getSheetByName(sheetName);

  if (!sh) return;

  const offset = coordsCol - mapCol;

  const formula = `=IF(RC[${offset}]="","",HYPERLINK("https://www.google.com/maps/search/?api=1&query="&ENCODEURL(RC[${offset}]),"فتح"))`;

  sh.getRange(2, mapCol, DEFAULT_ROWS, 1).setFormulaR1C1(formula);
}

function applyFormats_(ss) {
  [
    'Users',
    'Employees',
    'Teams',
    'Attendance',
    'Bonuses',
    'Work_Distribution',
    'Daily_Review',
    'Lists',
    'Audit_Log'
  ].forEach(name => formatSheet_(ss, name));

  setPlainText_(ss, 'Employees', 3);
  setPlainText_(ss, 'Teams', 5);
  setPlainText_(ss, 'Bonuses', 8);

  setDateFormat_(ss, 'Attendance', 6);
  setDateFormat_(ss, 'Bonuses', 6);
  setDateFormat_(ss, 'Bonuses', 17);
  setDateFormat_(ss, 'Work_Distribution', 2);
  setDateFormat_(ss, 'Daily_Review', 2);
  setDateFormat_(ss, 'Daily_Review', 13);
  setDateFormat_(ss, 'Daily_Review', 15);

  setWrap_(ss, 'Employees', 9);
  setWrap_(ss, 'Employees', 12);
  setWrap_(ss, 'Teams', 7);
  setWrap_(ss, 'Attendance', 12);
  setWrap_(ss, 'Bonuses', 18);
  setWrap_(ss, 'Work_Distribution', 12);
  setWrap_(ss, 'Daily_Review', 11);
}

function formatSheet_(ss, sheetName) {
  const sh = ss.getSheetByName(sheetName);

  if (!sh) return;

  const maxCols = sh.getLastColumn();

  sh.getRange(1, 1, DEFAULT_ROWS + 1, maxCols)
    .setFontFamily('Arial')
    .setFontSize(10)
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');

  sh.getRange(1, 1, 1, maxCols)
    .setFontSize(11)
    .setFontWeight('bold');

  sh.autoResizeColumns(1, maxCols);
}

function setPlainText_(ss, sheetName, col) {
  const sh = ss.getSheetByName(sheetName);

  if (sh) {
    sh.getRange(2, col, DEFAULT_ROWS, 1).setNumberFormat('@');
  }
}

function setDateFormat_(ss, sheetName, col) {
  const sh = ss.getSheetByName(sheetName);

  if (sh) {
    sh.getRange(2, col, DEFAULT_ROWS, 1).setNumberFormat('yyyy/MM/dd');
  }
}

function setWrap_(ss, sheetName, col) {
  const sh = ss.getSheetByName(sheetName);

  if (sh) {
    sh.getRange(2, col, DEFAULT_ROWS, 1).setWrap(true);
  }
}

/*******************************
 * USERS + DASHBOARD
 *******************************/

function normalizeRole_(role) {
  const value = String(role || '').trim().toLowerCase();

  if (['admin', 'مدير', 'ادمن'].includes(value)) return 'Admin';
  if (['supervisor', 'مشرف'].includes(value)) return 'Supervisor';
  if (['employee', 'موظف'].includes(value)) return 'Employee';

  return 'Guest';
}

function getCurrentUser() {
  const ss = getSS_();
  const sh = ss.getSheetByName('Users');
  const email = Session.getActiveUser().getEmail() || '';

  if (!sh || sh.getLastRow() < 2) {
    return {
      email,
      name: email || 'غير معروف',
      role: 'Guest',
      status: 'غير مفعل',
      authorized: false
    };
  }

  const values = sh.getRange(2, 1, sh.getLastRow() - 1, 9).getDisplayValues();

  const found = values.find(row =>
    String(row[1]).trim().toLowerCase() === String(email).trim().toLowerCase()
  );

  if (!found) {
    return {
      email,
      name: email || 'غير معروف',
      role: 'Guest',
      status: 'غير مفعل',
      authorized: false
    };
  }

  return {
    user_id: found[0],
    email: found[1],
    name: found[2],
    role: found[3],
    role_normalized: normalizeRole_(found[3]),
    employee_id: found[4],
    team_id: found[5],
    status: found[6],
    authorized: found[6] === 'نشط'
  };
}

function getCurrentUserRole_() {
  return normalizeRole_(getCurrentUser().role);
}

function getEmployeesRaw_() {
  ensureEmployeesStartDateColumn_();

  const ss = getSS_();
  const sh = ss.getSheetByName('Employees');

  if (!sh || sh.getLastRow() < 2) return [];

  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 14).getDisplayValues();

  return rows
    .filter(row => String(row[0] || row[1] || row[2]).trim() !== '')
    .map(row => ({
      employee_id: row[0],
      name: row[1],
      phone: row[2],
      status: row[3],
      team_id: row[4],
      team_name: row[5],
      job: row[6],
      supervisor: row[7],
      address: row[8],
      coordinates: row[9],
      map_url: row[9] ? buildMapLink(row[9]) : '',
      notes: row[11],
      email: row[12],
      start_date: row[13]
    }));
}

function getTeamsRaw_() {
  const ss = getSS_();
  const sh = ss.getSheetByName('Teams');

  if (!sh || sh.getLastRow() < 2) return [];

  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 7).getDisplayValues();

  return rows
    .filter(row => String(row[0] || row[1]).trim() !== '')
    .map(row => ({
      team_id: row[0],
      team_name: row[1],
      supervisor_employee_id: row[2],
      supervisor_name: row[3],
      supervisor_phone: row[4],
      status: row[5],
      notes: row[6]
    }));
}

function hasTeamAccess_(team, user, role) {
  if (role === 'Admin') return true;
  if (role === 'Supervisor') {
    const allowedTeamIds = getSupervisorTeamIds_(user);
    return allowedTeamIds.includes(team.team_id) || team.team_id === user.team_id;
  }
  if (role === 'Employee') {
    return team.team_id === user.team_id;
  }
  return false;
}

function requireAdmin_() {
  const user = getCurrentUser();

  if (!user.authorized || normalizeRole_(user.role) !== 'Admin') {
    throw new Error('ليس لديك صلاحية لتنفيذ هذه العملية.');
  }

  return user;
}

function getDashboardData() {
  const user = getCurrentUser();
  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy/MM/dd');
  const role = normalizeRole_(user.role);
  const hasAccess = user.authorized && ['Admin', 'Supervisor', 'Employee'].includes(role);

  const employees = getEmployees();
  const teams = getTeams();
  const attendanceToday = hasAccess ? getAttendanceToday() : [];
  const bonuses = hasAccess ? getBonusesRecent(500) : [];

  return {
    app: APP,
    user,
    today,
    counts: {
      employees: employees.length,
      teams: teams.length,
      users: user.authorized ? 1 : 0,
      attendanceToday: attendanceToday.length,
      bonusesPending: bonuses.filter(row => row.status === 'قيد المراجعة').length,
      bonusesApproved: bonuses.filter(row => row.status === 'مقبولة').length
    }
  };
}

function countNonEmpty_(ss, sheetName, col) {
  const sh = ss.getSheetByName(sheetName);

  if (!sh || sh.getLastRow() < 2) return 0;

  return sh
    .getRange(2, col, sh.getLastRow() - 1, 1)
    .getDisplayValues()
    .filter(row => String(row[0]).trim() !== '').length;
}

function countByValue_(ss, sheetName, col, value) {
  const sh = ss.getSheetByName(sheetName);

  if (!sh || sh.getLastRow() < 2) return 0;

  return sh
    .getRange(2, col, sh.getLastRow() - 1, 1)
    .getDisplayValues()
    .filter(row => String(row[0]).trim() === value).length;
}

function countAttendanceToday_(ss, today) {
  const user = getCurrentUser();
  const role = normalizeRole_(user.role);
  const sh = ss.getSheetByName('Attendance');

  if (!sh || sh.getLastRow() < 2) return 0;
  if (!['Admin', 'Supervisor', 'Employee'].includes(role)) return 0;

  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 15).getDisplayValues();

  return rows
    .filter(row => {
      const rowDate = String(row[5] || '').trim();
      if (rowDate !== today) return false;

      if (role === 'Admin') return true;
      if (role === 'Employee') {
        return String(row[1] || '').trim() === user.employee_id;
      }
      if (role === 'Supervisor') {
        const allowedTeamIds = getSupervisorTeamIds_(user);
        return allowedTeamIds.includes(String(row[3] || '').trim());
      }

      return false;
    })
    .length;
}

/*******************************
 * LISTS
 *******************************/

function getLists() {
  const ss = getSS_();
  const sh = ss.getSheetByName('Lists');

  if (!sh || sh.getLastRow() < 2) {
    return {
      statuses: [],
      roles: [],
      jobs: [],
      areas: [],
      dailyReviewRawStatuses: [],
      dailyReviewFinalStatuses: [],
      dailyReviewSources: [],
      dailyReviewApprovalStatuses: []
    };
  }

  const values = sh.getRange(2, 1, sh.getLastRow() - 1, Math.max(sh.getLastColumn(), 14)).getDisplayValues();

  const pick = colIndex =>
    values
      .map(row => String(row[colIndex] || '').trim())
      .filter(value => value !== '');

  return {
    statuses: pick(0),
    roles: pick(1),
    jobs: pick(2),
    areas: pick(9),
    dailyReviewRawStatuses: pick(10),
    dailyReviewFinalStatuses: pick(11),
    dailyReviewSources: pick(12),
    dailyReviewApprovalStatuses: pick(13)
  };
}

/*******************************
 * EMPLOYEES
 *******************************/

/*******************************
 * TEAMS
 *******************************/

function getTeams() {
  const ss = getSS_();
  const sh = ss.getSheetByName('Teams');

  if (!sh || sh.getLastRow() < 2) return [];

  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 7).getDisplayValues();
  const employees = getEmployees();
  const user = getCurrentUser();
  const role = normalizeRole_(user.role);

  const teams = rows
    .filter(row => String(row[0] || row[1]).trim() !== '')
    .map(row => {
      const teamId = row[0];
      const teamName = row[1];

      const members = employees.filter(emp => emp.team_id === teamId || emp.team_name === teamName);

      return {
        team_id: row[0],
        team_name: row[1],
        supervisor_employee_id: row[2],
        supervisor_name: row[3],
        supervisor_phone: row[4],
        status: row[5],
        notes: row[6],
        members_count: members.length,
        active_members_count: members.filter(emp => emp.status === 'نشط').length,
        members_names: members.map(emp => emp.name).join('، ')
      };
    });

  if (role === 'Admin') {
    return teams;
  }

  return teams.filter(team => hasTeamAccess_(team, user, role));
}

function getTeamOptions() {
  return getTeams()
    .filter(team => team.status !== 'موقوف' && team.status !== 'منتهي')
    .map(team => ({
      team_id: team.team_id,
      team_name: team.team_name,
      supervisor_name: team.supervisor_name,
      supervisor_phone: team.supervisor_phone
    }));
}

function addTeam(data) {
  requireAdmin_();

  const ss = getSS_();
  const sh = ss.getSheetByName('Teams');

  if (!sh) throw new Error('ورقة Teams غير موجودة. شغل setupDatabase أولاً.');

  const cleaned = cleanTeamData_(data);

  if (!cleaned.team_name) throw new Error('اسم التيم مطلوب.');

  if (teamNameExists_(cleaned.team_name, null)) {
    throw new Error('اسم التيم موجود مسبقاً.');
  }

  const supervisor = cleaned.supervisor_employee_id
    ? getEmployeeById_(cleaned.supervisor_employee_id)
    : null;

  const teamId = generateId('TEAM');

  sh.appendRow([
    teamId,
    cleaned.team_name,
    cleaned.supervisor_employee_id || '',
    supervisor ? supervisor.name : '',
    supervisor ? supervisor.phone : '',
    cleaned.status || 'نشط',
    cleaned.notes || ''
  ]);

  logAction('ADD_TEAM', 'Teams', teamId, JSON.stringify(cleaned));

  syncEmployeesSupervisorByTeam_(teamId);

  return {
    success: true,
    message: 'تمت إضافة التيم بنجاح',
    team_id: teamId
  };
}

function updateTeam(data) {
  requireAdmin_();

  const ss = getSS_();
  const sh = ss.getSheetByName('Teams');

  if (!sh) throw new Error('ورقة Teams غير موجودة.');

  const cleaned = cleanTeamData_(data);

  if (!cleaned.team_id) throw new Error('team_id مفقود.');
  if (!cleaned.team_name) throw new Error('اسم التيم مطلوب.');

  if (teamNameExists_(cleaned.team_name, cleaned.team_id)) {
    throw new Error('اسم التيم موجود مسبقاً.');
  }

  const row = findRowById_(sh, 1, cleaned.team_id);

  if (!row) throw new Error('لم يتم العثور على التيم.');

  const supervisor = cleaned.supervisor_employee_id
    ? getEmployeeById_(cleaned.supervisor_employee_id)
    : null;

  sh.getRange(row, 1, 1, 7).setValues([[
    cleaned.team_id,
    cleaned.team_name,
    cleaned.supervisor_employee_id || '',
    supervisor ? supervisor.name : '',
    supervisor ? supervisor.phone : '',
    cleaned.status || 'نشط',
    cleaned.notes || ''
  ]]);

  logAction('UPDATE_TEAM', 'Teams', cleaned.team_id, JSON.stringify(cleaned));

  syncEmployeesTeamName_(cleaned.team_id, cleaned.team_name, supervisor ? supervisor.name : '');
  syncEmployeesSupervisorByTeam_(cleaned.team_id);

  return {
    success: true,
    message: 'تم تحديث بيانات التيم بنجاح'
  };
}

function cleanTeamData_(data) {
  data = data || {};

  return {
    team_id: String(data.team_id || '').trim(),
    team_name: String(data.team_name || '').trim(),
    supervisor_employee_id: String(data.supervisor_employee_id || '').trim(),
    status: String(data.status || 'نشط').trim(),
    notes: String(data.notes || '').trim()
  };
}

function teamNameExists_(teamName, ignoreTeamId) {
  if (!teamName) return false;

  return getTeams().some(team =>
    String(team.team_name).trim() === String(teamName).trim() &&
    (!ignoreTeamId || team.team_id !== ignoreTeamId)
  );
}

function getTeamById_(teamId) {
  if (!teamId) return null;
  return getTeams().find(team => team.team_id === teamId) || null;
}

function syncEmployeesSupervisorByTeam_(teamId) {
  const ss = getSS_();
  const empSheet = ss.getSheetByName('Employees');

  if (!empSheet || empSheet.getLastRow() < 2) return;

  const team = getTeamById_(teamId);

  if (!team) return;

  const rows = empSheet.getRange(2, 1, empSheet.getLastRow() - 1, 12).getValues();

  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][4] || '').trim() === teamId) {
      const sheetRow = i + 2;
      empSheet.getRange(sheetRow, 6).setValue(team.team_name);
      empSheet.getRange(sheetRow, 8).setValue(team.supervisor_name || '');
    }
  }
}

function syncEmployeesTeamName_(teamId, teamName, supervisorName) {
  const ss = getSS_();
  const empSheet = ss.getSheetByName('Employees');

  if (!empSheet || empSheet.getLastRow() < 2) return;

  const rows = empSheet.getRange(2, 1, empSheet.getLastRow() - 1, 12).getValues();

  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][4] || '').trim() === teamId) {
      const sheetRow = i + 2;
      empSheet.getRange(sheetRow, 6).setValue(teamName || '');
      empSheet.getRange(sheetRow, 8).setValue(supervisorName || '');
    }
  }
}

/*******************************
 * ATTENDANCE
 *******************************/

function requireAttendanceAccess_() {
  const user = getCurrentUser();
  const role = normalizeRole_(user.role);

  if (!user.authorized) {
    throw new Error('المستخدم غير مفعل.');
  }

  if (!['Admin', 'Supervisor', 'Employee'].includes(role)) {
    throw new Error('ليس لديك صلاحية لتسجيل الحضور.');
  }

  return {
    user: user,
    role: role
  };
}

function resolveAttendanceEmployeeId_(selectedEmployeeId, user, role) {
  if (role === 'Admin') {
    if (!selectedEmployeeId) {
      throw new Error('اختر الموظف.');
    }

    return selectedEmployeeId;
  }

  if (role === 'Employee') {
    if (!user.employee_id) {
      throw new Error('حسابك غير مربوط بموظف. اربط employee_id داخل ورقة Users.');
    }

    return user.employee_id;
  }

  if (role === 'Supervisor') {
    if (!selectedEmployeeId) {
      throw new Error('اختر الموظف.');
    }

    const employee = getEmployeeById_(selectedEmployeeId);

    if (!employee) {
      throw new Error('لم يتم العثور على الموظف.');
    }

    const allowedTeamIds = getSupervisorTeamIds_(user);

    if (!allowedTeamIds.length) {
      throw new Error('حساب المشرف غير مربوط بأي تيم.');
    }

    if (!allowedTeamIds.includes(employee.team_id)) {
      throw new Error('لا يمكنك تسجيل حضور لموظف خارج تيمك.');
    }

    return selectedEmployeeId;
  }

  throw new Error('صلاحية غير معروفة.');
}

function getSupervisorTeamIds_(user) {
  const ids = [];

  if (user.team_id) {
    ids.push(user.team_id);
  }

  if (user.employee_id) {
    const teams = getTeamsRaw_();

    teams.forEach(team => {
      if (team.supervisor_employee_id === user.employee_id && team.team_id) {
        ids.push(team.team_id);
      }
    });
  }

  return [...new Set(ids)];
}

function addAttendance(data) {
  const access = requireAttendanceAccess_();

  const user = access.user;
  const role = access.role;

  const ss = getSS_();
  const sh = ss.getSheetByName('Attendance');

  if (!sh) {
    throw new Error('ورقة Attendance غير موجودة. شغل setupDatabase أولاً.');
  }

  const cleaned = cleanAttendanceData_(data);

  if (!cleaned.type) {
    throw new Error('اختر نوع العملية: حضور أو انصراف.');
  }

  if (!['حضور', 'انصراف'].includes(cleaned.type)) {
    throw new Error('نوع العملية غير صحيح.');
  }

  const finalEmployeeId = resolveAttendanceEmployeeId_(
    cleaned.employee_id,
    user,
    role
  );

  const employee = getEmployeeById_(finalEmployeeId);

  if (!employee) {
    throw new Error('لم يتم العثور على الموظف.');
  }

  const now = new Date();
  const timezone = Session.getScriptTimeZone();

  const today = Utilities.formatDate(now, timezone, 'yyyy/MM/dd');
  const time = Utilities.formatDate(now, timezone, 'HH:mm:ss');

  const attendanceId = generateId('ATT');

  const row = getFirstEmptyDataRow_(sh, 1);

  sh.getRange(row, 1, 1, 15).setValues([[
    attendanceId,
    employee.employee_id,
    employee.name,
    employee.team_id || '',
    employee.team_name || '',
    today,
    cleaned.type,
    time,
    cleaned.coordinates || '',
    '',
    'مسجل',
    cleaned.note || '',
    now,
    '',
    ''
  ]]);

  setAttendanceMapFormula_(sh, row);

  logAction('ADD_ATTENDANCE', 'Attendance', attendanceId, JSON.stringify({
    user_email: user.email,
    user_role: role,
    selected_employee_id: cleaned.employee_id,
    final_employee_id: employee.employee_id,
    employee_name: employee.name,
    type: cleaned.type,
    date: today,
    time: time,
    coordinates: cleaned.coordinates || ''
  }));

  return {
    success: true,
    message: 'تم تسجيل ' + cleaned.type + ' بنجاح',
    attendance_id: attendanceId
  };
}

function getAttendanceToday() {
  const user = getCurrentUser();
  const role = normalizeRole_(user.role);

  if (!['Admin', 'Supervisor', 'Employee'].includes(role)) return [];

  const ss = getSS_();
  const sh = ss.getSheetByName('Attendance');

  if (!sh || sh.getLastRow() < 2) return [];

  const timezone = Session.getScriptTimeZone();
  const today = Utilities.formatDate(new Date(), timezone, 'yyyy/MM/dd');

  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 15).getDisplayValues();

  return rows
    .filter(row => String(row[5]).trim() === today)
    .filter(row => {
      if (role === 'Admin') return true;
      if (role === 'Employee') {
        return String(row[1] || '').trim() === user.employee_id;
      }
      if (role === 'Supervisor') {
        const allowedTeamIds = getSupervisorTeamIds_(user);
        return allowedTeamIds.includes(String(row[3] || '').trim());
      }
      return false;
    })
    .map(row => ({
      attendance_id: row[0],
      employee_id: row[1],
      employee_name: row[2],
      team_id: row[3],
      team_name: row[4],
      date: row[5],
      type: row[6],
      time: row[7],
      coordinates: row[8],
      map_url: row[8] ? buildMapLink(row[8]) : '',
      status: row[10],
      note: row[11]
    }))
    .reverse();
}

function getAttendanceRecent(limit) {
  const user = getCurrentUser();
  const role = normalizeRole_(user.role);

  if (!['Admin', 'Supervisor', 'Employee'].includes(role)) return [];

  const ss = getSS_();
  const sh = ss.getSheetByName('Attendance');

  limit = Number(limit || 50);

  if (!sh || sh.getLastRow() < 2) return [];

  const lastRow = sh.getLastRow();
  const startRow = Math.max(2, lastRow - limit + 1);
  const numRows = lastRow - startRow + 1;

  let rows = sh.getRange(startRow, 1, numRows, 15).getDisplayValues();

  rows = rows
    .filter(row => String(row[0]).trim() !== '')
    .filter(row => {
      if (role === 'Admin') return true;
      if (role === 'Employee') {
        return String(row[1] || '').trim() === user.employee_id;
      }
      if (role === 'Supervisor') {
        const allowedTeamIds = getSupervisorTeamIds_(user);
        return allowedTeamIds.includes(String(row[3] || '').trim());
      }
      return false;
    })
    .map(row => ({
      attendance_id: row[0],
      employee_id: row[1],
      employee_name: row[2],
      team_id: row[3],
      team_name: row[4],
      date: row[5],
      type: row[6],
      time: row[7],
      coordinates: row[8],
      map_url: row[8] ? buildMapLink(row[8]) : '',
      status: row[10],
      note: row[11]
    }))
    .reverse();

  return rows;
}

function getAttendanceSummary() {
  const todayRows = getAttendanceToday();

  return {
    totalToday: todayRows.length,
    checkInToday: todayRows.filter(row => row.type === 'حضور').length,
    checkOutToday: todayRows.filter(row => row.type === 'انصراف').length
  };
}

function cleanAttendanceData_(data) {
  data = data || {};

  return {
    employee_id: String(data.employee_id || '').trim(),
    type: String(data.type || '').trim(),
    coordinates: String(data.coordinates || '').trim(),
    note: String(data.note || '').trim()
  };
}

function setAttendanceMapFormula_(sheet, row) {
  sheet
    .getRange(row, 10)
    .setFormula(`=IF(I${row}="","",HYPERLINK("https://www.google.com/maps/search/?api=1&query="&ENCODEURL(I${row}),"فتح"))`);
}


/*******************************
 * HELPERS
 *******************************/

function findRowById_(sheet, idCol, idValue) {
  const lastRow = sheet.getLastRow();

  if (lastRow < 2) return null;

  const values = sheet.getRange(2, idCol, lastRow - 1, 1).getDisplayValues();

  for (let i = 0; i < values.length; i++) {
    if (String(values[i][0]).trim() === String(idValue).trim()) {
      return i + 2;
    }
  }

  return null;
}

function generateId(prefix) {
  const time = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMddHHmmss');
  const random = Math.floor(Math.random() * 9000) + 1000;
  return `${prefix}-${time}-${random}`;
}

function buildMapLink(coords) {
  if (!coords) return '';
  return `https://www.google.com/maps/search/?api=1&query=${encodeURIComponent(coords)}`;
}

function logAction(action, targetSheet, targetId, details) {
  const ss = getSS_();
  const sh = ss.getSheetByName('Audit_Log');

  if (!sh) return;

  sh.appendRow([
    generateId('LOG'),
    new Date(),
    Session.getActiveUser().getEmail() || 'unknown',
    action,
    targetSheet,
    targetId,
    details
  ]);
}


/*******************************
 * ATTENDANCE EMPLOYEE OPTIONS
 *******************************/

function getAttendanceEmployeesForCurrentUser() {
  const access = requireAttendanceAccess_();

  const user = access.user;
  const role = access.role;

  const employees = getEmployees()
    .filter(emp => emp.status !== 'موقوف' && emp.status !== 'منتهي');

  if (role === 'Admin') {
    return employees.map(emp => ({
      employee_id: emp.employee_id,
      name: emp.name,
      phone: emp.phone,
      team_id: emp.team_id,
      team_name: emp.team_name,
      job: emp.job
    }));
  }

  if (role === 'Employee') {
    if (!user.employee_id) {
      throw new Error('حسابك غير مربوط بموظف داخل Users.');
    }

    return employees
      .filter(emp => emp.employee_id === user.employee_id)
      .map(emp => ({
        employee_id: emp.employee_id,
        name: emp.name,
        phone: emp.phone,
        team_id: emp.team_id,
        team_name: emp.team_name,
        job: emp.job
      }));
  }

  if (role === 'Supervisor') {
    const allowedTeamIds = getSupervisorTeamIds_(user);

    return employees
      .filter(emp => allowedTeamIds.includes(emp.team_id))
      .map(emp => ({
        employee_id: emp.employee_id,
        name: emp.name,
        phone: emp.phone,
        team_id: emp.team_id,
        team_name: emp.team_name,
        job: emp.job
      }));
  }

  return [];
}

/*******************************
 * USER SYNC
 *******************************/

function syncUsersFromEmployees() {
  requireAdmin_();

  const ss = getSS_();
  const userSheet = ss.getSheetByName('Users');

  if (!userSheet) {
    throw new Error('ورقة Users غير موجودة.');
  }

  const employees = getEmployees();

  const users = userSheet.getLastRow() >= 2
    ? userSheet.getRange(2, 1, userSheet.getLastRow() - 1, 9).getDisplayValues()
    : [];

  const supervisorEmployeeIds = getSupervisorEmployeeIds_();

  let created = 0;
  let updated = 0;
  let skippedNoEmail = 0;

  employees.forEach(emp => {
    const employeeId = String(emp.employee_id || '').trim();
    const name = String(emp.name || '').trim();
    const status = String(emp.status || '').trim();
    const teamId = String(emp.team_id || '').trim();
    const email = String(emp.email || '').trim().toLowerCase();

    if (!employeeId || !name) return;

    if (!email) {
      skippedNoEmail++;
      return;
    }

    const role = supervisorEmployeeIds.includes(employeeId)
      ? 'Supervisor'
      : 'Employee';

    const userStatus = status === 'نشط' ? 'نشط' : 'موقوف';

    const existingIndex = users.findIndex(row =>
      String(row[1] || '').trim().toLowerCase() === email
    );

    if (existingIndex >= 0) {
      const sheetRow = existingIndex + 2;

      userSheet.getRange(sheetRow, 3).setValue(name);
      userSheet.getRange(sheetRow, 4).setValue(role);
      userSheet.getRange(sheetRow, 5).setValue(employeeId);
      userSheet.getRange(sheetRow, 6).setValue(teamId);
      userSheet.getRange(sheetRow, 7).setValue(userStatus);

      updated++;
    } else {
      const row = getFirstEmptyDataRow_(userSheet, 1);

      userSheet.getRange(row, 1, 1, 9).setValues([[
        generateId('U'),
        email,
        name,
        role,
        employeeId,
        teamId,
        userStatus,
        '',
        'تم إنشاؤه تلقائياً من Employees'
      ]]);

      created++;
    }
  });

  logAction('SYNC_USERS_FROM_EMPLOYEES', 'Users', 'AUTO', JSON.stringify({
    created,
    updated,
    skippedNoEmail
  }));

  return {
    success: true,
    message:
      'تمت المزامنة | جديد: ' +
      created +
      ' | تحديث: ' +
      updated +
      ' | موظفين بدون إيميل: ' +
      skippedNoEmail
  };
}

function ensureEmployeesEmailColumn_() {
  const ss = getSS_();
  const sh = ss.getSheetByName('Employees');

  if (!sh) {
    throw new Error('ورقة Employees غير موجودة.');
  }

  const headerCell = sh.getRange(1, 13);
  const currentHeader = String(headerCell.getValue() || '').trim();

  if (currentHeader !== 'إيميل الموظف') {
    headerCell.setValue('إيميل الموظف');
    headerCell
      .setBackground('#17365d')
      .setFontColor('#ffffff')
      .setFontWeight('bold')
      .setHorizontalAlignment('center');

    sh.getRange(2, 13, DEFAULT_ROWS, 1).setNumberFormat('@');
    sh.autoResizeColumn(13);
  }
}

function getSupervisorEmployeeIds_() {
  const ss = getSS_();
  const sh = ss.getSheetByName('Teams');

  if (!sh || sh.getLastRow() < 2) return [];

  return sh
    .getRange(2, 3, sh.getLastRow() - 1, 1)
    .getDisplayValues()
    .map(row => String(row[0] || '').trim())
    .filter(value => value !== '');
}

/*******************************
 * MAINTENANCE
 *******************************/

function getFirstEmptyDataRow_(sheet, keyCol) {
  const startRow = 2;
  const maxRows = sheet.getMaxRows();

  const values = sheet
    .getRange(startRow, keyCol, maxRows - startRow + 1, 1)
    .getDisplayValues();

  for (let i = 0; i < values.length; i++) {
    if (!String(values[i][0] || '').trim()) {
      return startRow + i;
    }
  }

  sheet.insertRowsAfter(maxRows, 1);
  return maxRows + 1;
}

function getEmployeeById_(employeeId) {
  if (!employeeId) return null;
  const employees = getEmployeesRaw_();
  return employees.find(emp => emp.employee_id === employeeId) || null;
}

function phoneExists_(phone, ignoreEmployeeId) {
  if (!phone) return false;
  const employees = getEmployeesRaw_();
  const phoneStr = String(phone || '').trim();
  return employees.some(emp =>
    String(emp.phone || '').trim() === phoneStr &&
    (!ignoreEmployeeId || emp.employee_id !== ignoreEmployeeId)
  );
}

function employeeEmailExists_(email, ignoreEmployeeId) {
  if (!email) return false;
  const employees = getEmployeesRaw_();
  const emailStr = String(email || '').trim().toLowerCase();
  return employees.some(emp =>
    String(emp.email || '').trim().toLowerCase() === emailStr &&
    (!ignoreEmployeeId || emp.employee_id !== ignoreEmployeeId)
  );
}

function setEmployeeMapFormula_(sheet, row) {
  sheet
    .getRange(row, 11)
    .setFormula(`=IF(J${row}="","",HYPERLINK("https://www.google.com/maps/search/?api=1&query="&ENCODEURL(J${row}),"فتح"))`);
}

/*******************************
 * BONUSES
 *******************************/

function requireBonusAccess_() {
  const user = getCurrentUser();
  const role = normalizeRole_(user.role);

  if (!user.authorized) {
    throw new Error('المستخدم غير مفعل.');
  }

  if (!['Admin', 'Supervisor', 'Employee'].includes(role)) {
    throw new Error('ليس لديك صلاحية لإدارة المكافآت.');
  }

  return {
    user: user,
    role: role
  };
}

function resolveBonusEmployeeId_(selectedEmployeeId, user, role) {
  if (role === 'Admin') {
    if (!selectedEmployeeId) {
      throw new Error('اختر الموظف.');
    }

    return selectedEmployeeId;
  }

  if (role === 'Employee') {
    if (!user.employee_id) {
      throw new Error('حسابك غير مربوط بموظف داخل Users.');
    }

    return user.employee_id;
  }

  if (role === 'Supervisor') {
    if (!selectedEmployeeId) {
      throw new Error('اختر الموظف.');
    }

    const employee = getEmployeeById_(selectedEmployeeId);

    if (!employee) {
      throw new Error('لم يتم العثور على الموظف.');
    }

    const allowedTeamIds = getSupervisorTeamIds_(user);

    if (!allowedTeamIds.length) {
      throw new Error('حساب المشرف غير مربوط بأي تيم.');
    }

    if (!allowedTeamIds.includes(employee.team_id)) {
      throw new Error('لا يمكنك إضافة مكافأة لموظف خارج تيمك.');
    }

    return selectedEmployeeId;
  }

  throw new Error('صلاحية غير معروفة.');
}

function getBonusEmployeesForCurrentUser() {
  const access = requireBonusAccess_();

  const user = access.user;
  const role = access.role;

  const employees = getEmployees()
    .filter(emp => emp.status !== 'موقوف' && emp.status !== 'منتهي');

  if (role === 'Admin') {
    return employees.map(emp => ({
      employee_id: emp.employee_id,
      name: emp.name,
      phone: emp.phone,
      team_id: emp.team_id,
      team_name: emp.team_name,
      job: emp.job
    }));
  }

  if (role === 'Employee') {
    if (!user.employee_id) {
      throw new Error('حسابك غير مربوط بموظف داخل Users.');
    }

    return employees
      .filter(emp => emp.employee_id === user.employee_id)
      .map(emp => ({
        employee_id: emp.employee_id,
        name: emp.name,
        phone: emp.phone,
        team_id: emp.team_id,
        team_name: emp.team_name,
        job: emp.job
      }));
  }

  if (role === 'Supervisor') {
    const allowedTeamIds = getSupervisorTeamIds_(user);

    return employees
      .filter(emp => allowedTeamIds.includes(emp.team_id))
      .map(emp => ({
        employee_id: emp.employee_id,
        name: emp.name,
        phone: emp.phone,
        team_id: emp.team_id,
        team_name: emp.team_name,
        job: emp.job
      }));
  }

  return [];
}

function addBonus(data) {
  const access = requireBonusAccess_();

  const user = access.user;
  const role = access.role;

  const ss = getSS_();
  const sh = ss.getSheetByName('Bonuses');

  if (!sh) {
    throw new Error('ورقة Bonuses غير موجودة. شغل setupDatabase أولاً.');
  }

  const cleaned = cleanBonusData_(data);

  const finalEmployeeId = resolveBonusEmployeeId_(
    cleaned.employee_id,
    user,
    role
  );

  const employee = getEmployeeById_(finalEmployeeId);

  if (!employee) {
    throw new Error('لم يتم العثور على الموظف.');
  }

  if (!cleaned.subscriber_name) {
    throw new Error('اكتب اسم المشترك.');
  }

  if (!cleaned.subscriber_phone) {
    throw new Error('اكتب رقم المشترك.');
  }

 if (cleaned.proposed_amount && isNaN(Number(cleaned.proposed_amount))) {
  throw new Error('قيمة المكافأة المقترحة يجب أن تكون رقم.');
}

if (bonusSubscriberExists_(cleaned.subscriber_phone, cleaned.subscriber_code)) {
  throw new Error('هذا المشترك مضاف مسبقاً في المكافآت حسب الرقم أو اليوزر.');
}

const now = new Date();
const timezone = Session.getScriptTimeZone();
const today = Utilities.formatDate(now, timezone, 'yyyy/MM/dd');

  const bonusId = generateId('BON');
  const row = getFirstEmptyDataRow_(sh, 1);

  sh.getRange(row, 1, 1, 18).setValues([[
    bonusId,
    employee.employee_id,
    employee.name,
    employee.team_id || '',
    employee.team_name || '',
    today,
    cleaned.subscriber_name,
    cleaned.subscriber_phone,
    cleaned.subscriber_code,
    cleaned.area,
    cleaned.coordinates,
    '',
    cleaned.proposed_amount || '',
    '',
    'قيد المراجعة',
    '',
    '',
    cleaned.note || ''
  ]]);

  setBonusMapFormula_(sh, row);

  logAction('ADD_BONUS', 'Bonuses', bonusId, JSON.stringify({
    user_email: user.email,
    user_role: role,
    selected_employee_id: cleaned.employee_id,
    final_employee_id: employee.employee_id,
    employee_name: employee.name,
    subscriber_name: cleaned.subscriber_name,
    subscriber_phone: cleaned.subscriber_phone,
    proposed_amount: cleaned.proposed_amount || ''
  }));

  return {
    success: true,
    message: 'تمت إضافة المكافأة وهي الآن قيد المراجعة',
    bonus_id: bonusId
  };
}

function getBonusesRecent(limit) {
  const access = requireBonusAccess_();

  const user = access.user;
  const role = access.role;

  const ss = getSS_();
  const sh = ss.getSheetByName('Bonuses');

  limit = Number(limit || 100);

  if (!sh || sh.getLastRow() < 2) return [];

  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 18).getDisplayValues();

  let bonuses = rows
    .filter(row => String(row[0] || '').trim() !== '')
    .map(row => ({
      bonus_id: row[0],
      employee_id: row[1],
      employee_name: row[2],
      team_id: row[3],
      team_name: row[4],
      entry_date: row[5],
      subscriber_name: row[6],
      subscriber_phone: row[7],
      subscriber_code: row[8],
      area: row[9],
      coordinates: row[10],
      map_url: row[10] ? buildMapLink(row[10]) : '',
      proposed_amount: row[12],
      approved_amount: row[13],
      status: row[14],
      approved_by: row[15],
      approved_date: row[16],
      note: row[17]
    }));

  if (role === 'Employee') {
    bonuses = bonuses.filter(row => row.employee_id === user.employee_id);
  }

  if (role === 'Supervisor') {
    const allowedTeamIds = getSupervisorTeamIds_(user);
    bonuses = bonuses.filter(row => allowedTeamIds.includes(row.team_id));
  }

  return bonuses.reverse().slice(0, limit);
}

function updateBonusStatus(data) {
  const access = requireBonusAccess_();

  const user = access.user;
  const role = access.role;

  if (!['Admin', 'Supervisor'].includes(role)) {
    throw new Error('ليس لديك صلاحية لاعتماد المكافآت.');
  }

  const ss = getSS_();
  const sh = ss.getSheetByName('Bonuses');

  if (!sh) {
    throw new Error('ورقة Bonuses غير موجودة.');
  }

  data = data || {};

  const bonusId = String(data.bonus_id || '').trim();
  const status = String(data.status || '').trim();
  const approvedAmount = String(data.approved_amount || '').trim();
  const note = String(data.note || '').trim();

  if (!bonusId) {
    throw new Error('bonus_id مفقود.');
  }

  if (!['قيد المراجعة', 'مقبولة', 'مرفوضة', 'مدفوعة'].includes(status)) {
    throw new Error('حالة المكافأة غير صحيحة.');
  }

  if (approvedAmount && isNaN(Number(approvedAmount))) {
    throw new Error('قيمة المكافأة المعتمدة يجب أن تكون رقم.');
  }

  const row = findRowById_(sh, 1, bonusId);

  if (!row) {
    throw new Error('لم يتم العثور على المكافأة.');
  }

  const bonus = getBonusByRow_(sh, row);

  if (role === 'Supervisor') {
    const allowedTeamIds = getSupervisorTeamIds_(user);

    if (!allowedTeamIds.includes(bonus.team_id)) {
      throw new Error('لا يمكنك تعديل مكافأة خارج تيمك.');
    }
  }

  const timezone = Session.getScriptTimeZone();
  const today = Utilities.formatDate(new Date(), timezone, 'yyyy/MM/dd');

  sh.getRange(row, 14).setValue(approvedAmount || '');
  sh.getRange(row, 15).setValue(status);
  sh.getRange(row, 16).setValue(user.name || user.email || '');
  sh.getRange(row, 17).setValue(today);

  if (note) {
    sh.getRange(row, 18).setValue(note);
  }

  logAction('UPDATE_BONUS_STATUS', 'Bonuses', bonusId, JSON.stringify({
    user_email: user.email,
    user_role: role,
    status: status,
    approved_amount: approvedAmount || '',
    note: note || ''
  }));

  return {
    success: true,
    message: 'تم تحديث حالة المكافأة'
  };
}

function getBonusByRow_(sheet, row) {
  const values = sheet.getRange(row, 1, 1, 18).getDisplayValues()[0];

  return {
    bonus_id: values[0],
    employee_id: values[1],
    employee_name: values[2],
    team_id: values[3],
    team_name: values[4],
    entry_date: values[5],
    subscriber_name: values[6],
    subscriber_phone: values[7],
    subscriber_code: values[8],
    area: values[9],
    coordinates: values[10],
    proposed_amount: values[12],
    approved_amount: values[13],
    status: values[14],
    approved_by: values[15],
    approved_date: values[16],
    note: values[17]
  };
}

function getBonusSummary() {
  const bonuses = getBonusesRecent(500);

  return {
    total: bonuses.length,
    pending: bonuses.filter(row => row.status === 'قيد المراجعة').length,
    approved: bonuses.filter(row => row.status === 'مقبولة').length,
    rejected: bonuses.filter(row => row.status === 'مرفوضة').length,
    paid: bonuses.filter(row => row.status === 'مدفوعة').length
  };
}

function cleanBonusData_(data) {
  data = data || {};

  return {
    employee_id: String(data.employee_id || '').trim(),
    subscriber_name: String(data.subscriber_name || '').trim(),
    subscriber_phone: String(data.subscriber_phone || '').trim(),
    subscriber_code: String(data.subscriber_code || '').trim(),
    area: String(data.area || '').trim(),
    coordinates: String(data.coordinates || '').trim(),
    proposed_amount: String(data.proposed_amount || '').trim(),
    note: String(data.note || '').trim()
  };
}

function setBonusMapFormula_(sheet, row) {
  sheet
    .getRange(row, 12)
    .setFormula(`=IF(K${row}="","",HYPERLINK("https://www.google.com/maps/search/?api=1&query="&ENCODEURL(K${row}),"فتح"))`);
}
function bonusSubscriberExists_(subscriberPhone, subscriberCode) {
  const ss = getSS_();
  const sh = ss.getSheetByName('Bonuses');

  if (!sh || sh.getLastRow() < 2) return false;

  const phone = String(subscriberPhone || '').trim();
  const code = String(subscriberCode || '').trim().toLowerCase();

  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 18).getDisplayValues();

  return rows.some(row => {
    const existingPhone = String(row[7] || '').trim();
    const existingCode = String(row[8] || '').trim().toLowerCase();

    const samePhone = phone && existingPhone === phone;
    const sameCode = code && existingCode === code;

    return samePhone || sameCode;
  });
}
/*******************************
 * EMPLOYEE START DATE PATCH
 *******************************/

function ensureEmployeesStartDateColumn_() {
  ensureEmployeesEmailColumn_();

  const ss = getSS_();
  const sh = ss.getSheetByName('Employees');

  if (!sh) {
    throw new Error('ورقة Employees غير موجودة.');
  }

  if (sh.getMaxColumns() < 14) {
    sh.insertColumnsAfter(sh.getMaxColumns(), 14 - sh.getMaxColumns());
  }

  const headerCell = sh.getRange(1, 14);
  const currentHeader = String(headerCell.getValue() || '').trim();

  if (currentHeader !== 'تاريخ المباشرة') {
    headerCell.setValue('تاريخ المباشرة');
    headerCell
      .setBackground('#17365d')
      .setFontColor('#ffffff')
      .setFontWeight('bold')
      .setHorizontalAlignment('center');

    sh.getRange(2, 14, DEFAULT_ROWS, 1).setNumberFormat('yyyy/MM/dd');
    sh.autoResizeColumn(14);
  }
}

function isValidDateText_(dateText) {
  if (!dateText) return true;

  const value = String(dateText || '').trim();

  return /^\d{4}[-/]\d{2}[-/]\d{2}$/.test(value);
}

function getEmployees() {
  const user = getCurrentUser();
  const role = normalizeRole_(user.role);
  const employees = getEmployeesRaw_();

  if (role === 'Admin') {
    return employees;
  }

  if (role === 'Supervisor') {
    const allowedTeamIds = getSupervisorTeamIds_(user);
    return employees.filter(emp =>
      emp.employee_id === user.employee_id ||
      (emp.team_id && allowedTeamIds.includes(emp.team_id))
    );
  }

  if (role === 'Employee') {
    return employees.filter(emp => emp.employee_id === user.employee_id);
  }

  return [];
}

function addEmployee(data) {
  requireAdmin_();
  ensureEmployeesStartDateColumn_();

  const ss = getSS_();
  const sh = ss.getSheetByName('Employees');

  if (!sh) throw new Error('ورقة Employees غير موجودة. شغل setupDatabase أولاً.');

  const cleaned = cleanEmployeeData_(data);

  if (!cleaned.name) throw new Error('اسم الموظف مطلوب.');
  if (!cleaned.phone) throw new Error('رقم الهاتف مطلوب.');

  if (phoneExists_(cleaned.phone, null)) {
    throw new Error('رقم الهاتف موجود مسبقاً لموظف آخر.');
  }

  if (cleaned.email && !isValidEmail_(cleaned.email)) {
    throw new Error('صيغة الإيميل غير صحيحة.');
  }

  if (cleaned.email && employeeEmailExists_(cleaned.email, null)) {
    throw new Error('الإيميل موجود مسبقاً لموظف آخر.');
  }

  if (cleaned.start_date && !isValidDateText_(cleaned.start_date)) {
    throw new Error('صيغة تاريخ المباشرة يجب أن تكون بهذا الشكل: 2026/06/20');
  }

  const team = getTeamById_(cleaned.team_id);
  const employeeId = generateId('EMP');
  const row = getFirstEmptyDataRow_(sh, 1);

  sh.getRange(row, 1, 1, 14).setValues([[
    employeeId,
    cleaned.name,
    cleaned.phone,
    cleaned.status || 'نشط',
    cleaned.team_id || '',
    team ? team.team_name : '',
    cleaned.job || '',
    team ? team.supervisor_name : '',
    cleaned.address || '',
    cleaned.coordinates || '',
    '',
    cleaned.notes || '',
    cleaned.email || '',
    cleaned.start_date || ''
  ]]);

  setEmployeeMapFormula_(sh, row);

  logAction('ADD_EMPLOYEE', 'Employees', employeeId, JSON.stringify(cleaned));

  return {
    success: true,
    message: 'تمت إضافة الموظف بنجاح',
    employee_id: employeeId
  };
}

function updateEmployee(data) {
  requireAdmin_();
  ensureEmployeesStartDateColumn_();

  const ss = getSS_();
  const sh = ss.getSheetByName('Employees');

  if (!sh) throw new Error('ورقة Employees غير موجودة.');

  const cleaned = cleanEmployeeData_(data);

  if (!cleaned.employee_id) throw new Error('employee_id مفقود.');
  if (!cleaned.name) throw new Error('اسم الموظف مطلوب.');
  if (!cleaned.phone) throw new Error('رقم الهاتف مطلوب.');

  if (phoneExists_(cleaned.phone, cleaned.employee_id)) {
    throw new Error('رقم الهاتف موجود مسبقاً لموظف آخر.');
  }

  if (cleaned.email && !isValidEmail_(cleaned.email)) {
    throw new Error('صيغة الإيميل غير صحيحة.');
  }

  if (cleaned.email && employeeEmailExists_(cleaned.email, cleaned.employee_id)) {
    throw new Error('الإيميل موجود مسبقاً لموظف آخر.');
  }

  if (cleaned.start_date && !isValidDateText_(cleaned.start_date)) {
    throw new Error('صيغة تاريخ المباشرة يجب أن تكون بهذا الشكل: 2026/06/20');
  }

  const row = findRowById_(sh, 1, cleaned.employee_id);

  if (!row) throw new Error('لم يتم العثور على الموظف.');

  const team = getTeamById_(cleaned.team_id);

  sh.getRange(row, 1, 1, 14).setValues([[
    cleaned.employee_id,
    cleaned.name,
    cleaned.phone,
    cleaned.status || 'نشط',
    cleaned.team_id || '',
    team ? team.team_name : '',
    cleaned.job || '',
    team ? team.supervisor_name : '',
    cleaned.address || '',
    cleaned.coordinates || '',
    '',
    cleaned.notes || '',
    cleaned.email || '',
    cleaned.start_date || ''
  ]]);

  setEmployeeMapFormula_(sh, row);

  logAction('UPDATE_EMPLOYEE', 'Employees', cleaned.employee_id, JSON.stringify(cleaned));

  return {
    success: true,
    message: 'تم تحديث بيانات الموظف بنجاح'
  };
}

function cleanEmployeeData_(data) {
  data = data || {};

  return {
    employee_id: String(data.employee_id || '').trim(),
    name: String(data.name || '').trim(),
    phone: String(data.phone || '').trim(),
    status: String(data.status || 'نشط').trim(),
    team_id: String(data.team_id || '').trim(),
    job: String(data.job || '').trim(),
    address: String(data.address || '').trim(),
    coordinates: String(data.coordinates || '').trim(),
    notes: String(data.notes || '').trim(),
    email: String(data.email || '').trim().toLowerCase(),
    start_date: String(data.start_date || '').trim()
  };
}

function compactEmployeesSheet() {
  requireAdmin_();
  ensureEmployeesStartDateColumn_();

  const ss = getSS_();
  const sh = ss.getSheetByName('Employees');

  if (!sh) {
    throw new Error('ورقة Employees غير موجودة.');
  }

  const employees = getEmployeesRaw_()
    .filter(emp => emp.employee_id && !String(emp.employee_id).startsWith('TEST-'));

  sh.getRange(2, 1, sh.getMaxRows() - 1, 14).clearContent();

  if (!employees.length) {
    return {
      success: true,
      message: 'لا توجد بيانات موظفين لنقلها.'
    };
  }

  const rows = employees.map(emp => [
    emp.employee_id,
    emp.name,
    emp.phone,
    emp.status,
    emp.team_id,
    emp.team_name,
    emp.job,
    emp.supervisor,
    emp.address,
    emp.coordinates,
    '',
    emp.notes,
    emp.email,
    emp.start_date
  ]);

  sh.getRange(2, 1, rows.length, 14).setValues(rows);

  for (let i = 0; i < rows.length; i++) {
    setEmployeeMapFormula_(sh, i + 2);
  }

  return {
    success: true,
    message: 'تم ترتيب بيانات الموظفين وتحديث حقل تاريخ المباشرة. العدد: ' + employees.length
  };
}
/*******************************
 * LEAVES
 *******************************/

function setupLeavesSheet() {
  const ss = getSS_();

  let sh = ss.getSheetByName('Leaves');

  if (!sh) {
    sh = ss.insertSheet('Leaves');
  }

  const headers = [
    'leave_id',
    'employee_id',
    'اسم الموظف',
    'team_id',
    'اسم التيم',
    'نوع الإجازة',
    'من تاريخ',
    'إلى تاريخ',
    'عدد الأيام',
    'الحالة',
    'requested_by',
    'approved_by',
    'approved_at',
    'ملاحظة',
    'created_at'
  ];

  if (sh.getMaxColumns() < headers.length) {
    sh.insertColumnsAfter(sh.getMaxColumns(), headers.length - sh.getMaxColumns());
  }

  if (sh.getMaxRows() < DEFAULT_ROWS + 1) {
    sh.insertRowsAfter(sh.getMaxRows(), DEFAULT_ROWS + 1 - sh.getMaxRows());
  }

  sh.getRange(1, 1, 1, headers.length).setValues([headers]);

  sh.getRange(1, 1, 1, headers.length)
    .setBackground('#0f766e')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');

  sh.setFrozenRows(1);
  sh.setRightToLeft(true);

  if (!sh.getFilter()) {
    sh.getRange(1, 1, DEFAULT_ROWS + 1, headers.length).createFilter();
  }

  sh.getRange(2, 7, DEFAULT_ROWS, 2).setNumberFormat('yyyy/MM/dd');
  sh.getRange(2, 9, DEFAULT_ROWS, 1).setNumberFormat('0');
  sh.getRange(2, 15, DEFAULT_ROWS, 1).setNumberFormat('yyyy/MM/dd HH:mm:ss');

  sh.autoResizeColumns(1, headers.length);

  logAction('SETUP_LEAVES_SHEET', 'Leaves', 'SYSTEM', 'Leaves sheet created or updated');

  return {
    success: true,
    message: 'تم إنشاء / تحديث شيت الإجازات بنجاح'
  };
}

function requireLeaveAccess_() {
  const user = getCurrentUser();
  const role = normalizeRole_(user.role);

  if (!user.authorized) {
    throw new Error('المستخدم غير مفعل.');
  }

  if (!['Admin', 'Supervisor', 'Employee'].includes(role)) {
    throw new Error('ليس لديك صلاحية لإدارة الإجازات.');
  }

  return {
    user: user,
    role: role
  };
}

function resolveLeaveEmployeeId_(selectedEmployeeId, user, role) {
  if (role === 'Admin') {
    if (!selectedEmployeeId) {
      throw new Error('اختر الموظف.');
    }

    return selectedEmployeeId;
  }

  if (role === 'Employee') {
    if (!user.employee_id) {
      throw new Error('حسابك غير مربوط بموظف داخل Users.');
    }

    return user.employee_id;
  }

  if (role === 'Supervisor') {
    if (!selectedEmployeeId) {
      throw new Error('اختر الموظف.');
    }

    const employee = getEmployeeById_(selectedEmployeeId);

    if (!employee) {
      throw new Error('لم يتم العثور على الموظف.');
    }

    const allowedTeamIds = getSupervisorTeamIds_(user);

    if (!allowedTeamIds.length) {
      throw new Error('حساب المشرف غير مربوط بأي تيم.');
    }

    if (!allowedTeamIds.includes(employee.team_id)) {
      throw new Error('لا يمكنك إضافة إجازة لموظف خارج تيمك.');
    }

    return selectedEmployeeId;
  }

  throw new Error('صلاحية غير معروفة.');
}

function getLeaveEmployeesForCurrentUser() {
  const access = requireLeaveAccess_();

  const user = access.user;
  const role = access.role;

  const employees = getEmployees()
    .filter(emp => emp.status !== 'موقوف' && emp.status !== 'منتهي');

  if (role === 'Admin') {
    return employees.map(emp => ({
      employee_id: emp.employee_id,
      name: emp.name,
      phone: emp.phone,
      team_id: emp.team_id,
      team_name: emp.team_name,
      job: emp.job
    }));
  }

  if (role === 'Employee') {
    if (!user.employee_id) {
      throw new Error('حسابك غير مربوط بموظف داخل Users.');
    }

    return employees
      .filter(emp => emp.employee_id === user.employee_id)
      .map(emp => ({
        employee_id: emp.employee_id,
        name: emp.name,
        phone: emp.phone,
        team_id: emp.team_id,
        team_name: emp.team_name,
        job: emp.job
      }));
  }

  if (role === 'Supervisor') {
    const allowedTeamIds = getSupervisorTeamIds_(user);

    return employees
      .filter(emp => allowedTeamIds.includes(emp.team_id))
      .map(emp => ({
        employee_id: emp.employee_id,
        name: emp.name,
        phone: emp.phone,
        team_id: emp.team_id,
        team_name: emp.team_name,
        job: emp.job
      }));
  }

  return [];
}

function addLeaveRequest(data) {
  setupLeavesSheet();

  const access = requireLeaveAccess_();

  const user = access.user;
  const role = access.role;

  const ss = getSS_();
  const sh = ss.getSheetByName('Leaves');

  if (!sh) {
    throw new Error('ورقة Leaves غير موجودة.');
  }

  const cleaned = cleanLeaveData_(data);

  const finalEmployeeId = resolveLeaveEmployeeId_(
    cleaned.employee_id,
    user,
    role
  );

  const employee = getEmployeeById_(finalEmployeeId);

  if (!employee) {
    throw new Error('لم يتم العثور على الموظف.');
  }

  if (!cleaned.leave_type) {
    throw new Error('اختر نوع الإجازة.');
  }

  if (!cleaned.start_date) {
    throw new Error('اختر تاريخ بداية الإجازة.');
  }

  if (!cleaned.end_date) {
    throw new Error('اختر تاريخ نهاية الإجازة.');
  }

  const startDate = parseDateOnly_(cleaned.start_date);
  const endDate = parseDateOnly_(cleaned.end_date);

  if (endDate.getTime() < startDate.getTime()) {
    throw new Error('تاريخ نهاية الإجازة لا يمكن أن يكون قبل تاريخ البداية.');
  }

  const daysCount = countDaysInclusive_(startDate, endDate);

  if (employee.start_date) {
    const employeeStartDate = parseDateOnly_(employee.start_date);

    if (startDate.getTime() < employeeStartDate.getTime()) {
      throw new Error('لا يمكن تسجيل إجازة قبل تاريخ مباشرة الموظف.');
    }
  }

  const leaveId = generateId('LEAVE');
  const row = getFirstEmptyDataRow_(sh, 1);

 const status = 'قيد المراجعة';

  const now = new Date();

  sh.getRange(row, 1, 1, 15).setValues([[
    leaveId,
    employee.employee_id,
    employee.name,
    employee.team_id || '',
    employee.team_name || '',
    cleaned.leave_type,
    formatDateOnly_(startDate),
    formatDateOnly_(endDate),
    daysCount,
    status,
    user.name || user.email || '',
'',
'',
cleaned.note || '',
now
  ]]);

  logAction('ADD_LEAVE_REQUEST', 'Leaves', leaveId, JSON.stringify({
    user_email: user.email,
    user_role: role,
    employee_id: employee.employee_id,
    employee_name: employee.name,
    leave_type: cleaned.leave_type,
    start_date: cleaned.start_date,
    end_date: cleaned.end_date,
    days_count: daysCount,
    status: status
  }));

  return {
    success: true,
    message: status === 'مقبولة'
      ? 'تم تسجيل الإجازة وقبولها'
      : 'تم إرسال طلب الإجازة وهو الآن قيد المراجعة',
    leave_id: leaveId
  };
}

function getLeavesRecent(limit) {
  setupLeavesSheet();

  const access = requireLeaveAccess_();

  const user = access.user;
  const role = access.role;

  const ss = getSS_();
  const sh = ss.getSheetByName('Leaves');

  limit = Number(limit || 100);

  if (!sh || sh.getLastRow() < 2) return [];

  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 15).getDisplayValues();

  let leaves = rows
    .filter(row => String(row[0] || '').trim() !== '')
    .map(row => ({
      leave_id: row[0],
      employee_id: row[1],
      employee_name: row[2],
      team_id: row[3],
      team_name: row[4],
      leave_type: row[5],
      start_date: row[6],
      end_date: row[7],
      days_count: row[8],
      status: row[9],
      requested_by: row[10],
      approved_by: row[11],
      approved_at: row[12],
      note: row[13],
      created_at: row[14]
    }));

  if (role === 'Employee') {
    leaves = leaves.filter(row => row.employee_id === user.employee_id);
  }

  if (role === 'Supervisor') {
    const allowedTeamIds = getSupervisorTeamIds_(user);
    leaves = leaves.filter(row => allowedTeamIds.includes(row.team_id));
  }

  return leaves.reverse().slice(0, limit);
}

function updateLeaveStatus(data) {
  setupLeavesSheet();

  const access = requireLeaveAccess_();

  const user = access.user;
  const role = access.role;

  if (!['Admin', 'Supervisor'].includes(role)) {
    throw new Error('ليس لديك صلاحية لاعتماد الإجازات.');
  }

  const ss = getSS_();
  const sh = ss.getSheetByName('Leaves');

  if (!sh) {
    throw new Error('ورقة Leaves غير موجودة.');
  }

  data = data || {};

  const leaveId = String(data.leave_id || '').trim();
  const status = String(data.status || '').trim();
  const note = String(data.note || '').trim();

  if (!leaveId) {
    throw new Error('leave_id مفقود.');
  }

  if (!['قيد المراجعة', 'مقبولة', 'مرفوضة'].includes(status)) {
    throw new Error('حالة الإجازة غير صحيحة.');
  }

  const row = findRowById_(sh, 1, leaveId);

  if (!row) {
    throw new Error('لم يتم العثور على الإجازة.');
  }

  const leave = getLeaveByRow_(sh, row);

  if (role === 'Supervisor') {
    const allowedTeamIds = getSupervisorTeamIds_(user);

    if (!allowedTeamIds.includes(leave.team_id)) {
      throw new Error('لا يمكنك تعديل إجازة خارج تيمك.');
    }
  }

  const now = new Date();

  sh.getRange(row, 10).setValue(status);
  sh.getRange(row, 12).setValue(user.name || user.email || '');
  sh.getRange(row, 13).setValue(now);

  if (note) {
    sh.getRange(row, 14).setValue(note);
  }

  logAction('UPDATE_LEAVE_STATUS', 'Leaves', leaveId, JSON.stringify({
    user_email: user.email,
    user_role: role,
    status: status,
    note: note || ''
  }));

  return {
    success: true,
    message: 'تم تحديث حالة الإجازة'
  };
}

function getLeaveByRow_(sheet, row) {
  const values = sheet.getRange(row, 1, 1, 15).getDisplayValues()[0];

  return {
    leave_id: values[0],
    employee_id: values[1],
    employee_name: values[2],
    team_id: values[3],
    team_name: values[4],
    leave_type: values[5],
    start_date: values[6],
    end_date: values[7],
    days_count: values[8],
    status: values[9],
    requested_by: values[10],
    approved_by: values[11],
    approved_at: values[12],
    note: values[13],
    created_at: values[14]
  };
}

function getLeaveSummary() {
  const leaves = getLeavesRecent(500);

  return {
    total: leaves.length,
    pending: leaves.filter(row => row.status === 'قيد المراجعة').length,
    approved: leaves.filter(row => row.status === 'مقبولة').length,
    rejected: leaves.filter(row => row.status === 'مرفوضة').length
  };
}

function employeeHasApprovedLeaveOnDate_(employeeId, dateText) {
  setupLeavesSheet();

  const ss = getSS_();
  const sh = ss.getSheetByName('Leaves');

  if (!sh || sh.getLastRow() < 2) return false;

  const targetDate = parseDateOnly_(dateText);

  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 15).getDisplayValues();

  return rows.some(row => {
    const rowEmployeeId = String(row[1] || '').trim();
    const startDateText = String(row[6] || '').trim();
    const endDateText = String(row[7] || '').trim();
    const status = String(row[9] || '').trim();

    if (rowEmployeeId !== employeeId) return false;
    if (status !== 'مقبولة') return false;
    if (!startDateText || !endDateText) return false;

    const startDate = parseDateOnly_(startDateText);
    const endDate = parseDateOnly_(endDateText);

    return targetDate.getTime() >= startDate.getTime() &&
      targetDate.getTime() <= endDate.getTime();
  });
}

function cleanLeaveData_(data) {
  data = data || {};

  return {
    employee_id: String(data.employee_id || '').trim(),
    leave_type: String(data.leave_type || '').trim(),
    start_date: String(data.start_date || '').trim(),
    end_date: String(data.end_date || '').trim(),
    note: String(data.note || '').trim()
  };
}

function parseDateOnly_(dateText) {
  const value = String(dateText || '').trim().replace(/-/g, '/');
  const parts = value.split('/').map(Number);

  if (parts.length !== 3 || !parts[0] || !parts[1] || !parts[2]) {
    throw new Error('صيغة التاريخ غير صحيحة. استخدم 2026/06/20');
  }

  return new Date(parts[0], parts[1] - 1, parts[2]);
}

function formatDateOnly_(date) {
  return Utilities.formatDate(date, Session.getScriptTimeZone(), 'yyyy/MM/dd');
}

function countDaysInclusive_(startDate, endDate) {
  const oneDay = 24 * 60 * 60 * 1000;
  return Math.floor((endDate.getTime() - startDate.getTime()) / oneDay) + 1;
}

/*******************************
 * DAILY REVIEW
 *******************************/

function requireDailyReviewAccess_() {
  const user = getCurrentUser();
  const role = normalizeRole_(user.role);

  if (!user.authorized) {
    throw new Error('المستخدم غير مفعل.');
  }

  if (!['Admin', 'Supervisor'].includes(role)) {
    throw new Error('ليس لديك صلاحية لإدارة مراجعة اليوم.');
  }

  return {
    user: user,
    role: role
  };
}

function getDailyReviewEmployeeScope_(user, role) {
  const employees = getEmployeesRaw_()
    .filter(emp => emp.status === 'نشط');

  if (role === 'Admin') {
    return employees;
  }

  if (role === 'Supervisor') {
    const allowedTeamIds = getSupervisorTeamIds_(user);
    return employees.filter(emp => allowedTeamIds.includes(emp.team_id));
  }

  if (role === 'Employee' && user.employee_id) {
    return employees.filter(emp => emp.employee_id === user.employee_id);
  }

  return [];
}

function resolveDailyReviewEmployeeId_(selectedEmployeeId, user, role) {
  const employeeId = String(selectedEmployeeId || '').trim();

  if (!employeeId) {
    throw new Error('اختر الموظف.');
  }

  if (!['Admin', 'Supervisor'].includes(role)) {
    throw new Error('ليس لديك صلاحية لإدارة مراجعة اليوم.');
  }

  const employee = getDailyReviewEmployeeScope_(user, role)
    .find(emp => emp.employee_id === employeeId);

  if (!employee) {
    throw new Error('لا يمكنك مراجعة هذا الموظف أو الموظف غير نشط.');
  }

  return employeeId;
}

function getDailyReviewEmployees() {
  const access = requireDailyReviewAccess_();

  return getDailyReviewEmployeeScope_(access.user, access.role)
    .map(emp => ({
      employee_id: emp.employee_id,
      name: emp.name,
      team_id: emp.team_id,
      team_name: emp.team_name,
      job: emp.job
    }));
}

function getDailyReviewSheet_() {
  const ss = getSS_();
  setupDailyReviewSheet_(ss);
  return ss.getSheetByName('Daily_Review');
}

function normalizeDailyReviewDate_(dateText) {
  const value = String(dateText || '').trim();

  if (!value) {
    throw new Error('اختر التاريخ.');
  }

  return formatDateOnly_(parseDateOnly_(value));
}

function isDailyReviewAbsenceStatus_(status) {
  return ['غائب مؤكد', 'غياب بعذر', 'غياب بدون عذر'].includes(String(status || '').trim());
}

function isDailyReviewPresentStatus_(status) {
  return ['حاضر', 'حاضر يدوي', 'مهمة خارجية', 'استئذان'].includes(String(status || '').trim());
}

function getDailyReviewRawStatus_(hasAttendance, hasLeave) {
  if (hasAttendance) return 'has_attendance';
  if (hasLeave) return 'has_leave';
  return 'no_attendance';
}

function validateDailyReviewValues_(finalStatus, approvalStatus, source) {
  if (finalStatus && !getDailyReviewFinalStatuses_().includes(finalStatus)) {
    throw new Error('الحالة النهائية غير صحيحة.');
  }

  if (!getDailyReviewApprovalStatuses_().includes(approvalStatus)) {
    throw new Error('حالة المراجعة غير صحيحة.');
  }

  if (!getDailyReviewSources_().includes(source)) {
    throw new Error('مصدر المراجعة غير صحيح.');
  }
}

function findDailyReviewRow_(sheet, employeeId, dateText) {
  const lastRow = sheet.getLastRow();

  if (lastRow < 2) return null;

  const rows = sheet.getRange(2, 1, lastRow - 1, 15).getDisplayValues();

  for (let i = 0; i < rows.length; i++) {
    if (
      String(rows[i][1] || '').trim() === dateText &&
      String(rows[i][2] || '').trim() === employeeId
    ) {
      return i + 2;
    }
  }

  return null;
}

function getDailyReviewByRow_(sheet, row) {
  const values = sheet.getRange(row, 1, 1, 15).getDisplayValues()[0];

  return {
    review_id: values[0],
    date: values[1],
    employee_id: values[2],
    employee_name: values[3],
    team_id: values[4],
    team_name: values[5],
    raw_status: values[6],
    final_status: values[7],
    source: values[8],
    approval_status: values[9],
    note: values[10],
    created_by: values[11],
    created_at: values[12],
    reviewed_by: values[13],
    reviewed_at: values[14]
  };
}

function canAccessDailyReviewRow_(row, user, role) {
  if (role === 'Admin') return true;

  if (role === 'Supervisor') {
    return getSupervisorTeamIds_(user).includes(row.team_id);
  }

  return role === 'Employee' && row.employee_id === user.employee_id;
}

function validateDailyReviewBusinessRules_(employeeId, dateText, finalStatus, approvalStatus) {
  const date = parseDateOnly_(dateText);
  const attendanceMap = buildAttendanceMap_(date, date);
  const leaveMap = buildApprovedLeaveMap_(date, date);
  const key = employeeId + '|' + dateText;
  const hasAttendance = !!attendanceMap[key];
  const hasLeave = !!leaveMap[key];

  if (approvalStatus !== 'ملغي' && isDailyReviewAbsenceStatus_(finalStatus) && hasAttendance) {
    throw new Error('لا يمكن تأكيد الغياب مع وجود سجل حضور.');
  }

  if (approvalStatus !== 'ملغي' && isDailyReviewAbsenceStatus_(finalStatus) && hasLeave) {
    throw new Error('لا يمكن تأكيد الغياب مع وجود إجازة مقبولة.');
  }

  if (finalStatus === 'حاضر يدوي' && hasAttendance) {
    throw new Error('الحضور اليدوي يستخدم فقط عند عدم وجود سجل حضور.');
  }

  return {
    hasAttendance: hasAttendance,
    hasLeave: hasLeave,
    rawStatus: getDailyReviewRawStatus_(hasAttendance, hasLeave)
  };
}

function generateDailyReview(dateText) {
  const access = requireDailyReviewAccess_();
  const dateKey = normalizeDailyReviewDate_(dateText);
  const date = parseDateOnly_(dateKey);
  const employees = getDailyReviewEmployeeScope_(access.user, access.role);
  const sh = getDailyReviewSheet_();
  const attendanceMap = buildAttendanceMap_(date, date);
  const leaveMap = buildApprovedLeaveMap_(date, date);
  const reviewMap = buildDailyReviewAnyMap_(date, date);
  const now = new Date();
  const createdBy = access.user.name || access.user.email || '';
  const rows = [];
  let skipped = 0;

  employees.forEach(emp => {
    const key = emp.employee_id + '|' + dateKey;

    if (attendanceMap[key] || leaveMap[key] || reviewMap[key]) {
      skipped++;
      return;
    }

    rows.push([
      generateId('DR'),
      dateKey,
      emp.employee_id,
      emp.name,
      emp.team_id || '',
      emp.team_name || '',
      'no_attendance',
      '',
      'auto_suggested',
      'قيد المراجعة',
      '',
      createdBy,
      now,
      '',
      ''
    ]);
  });

  if (rows.length) {
    const row = getFirstEmptyDataRow_(sh, 1);
    sh.getRange(row, 1, rows.length, 15).setValues(rows);
  }

  logAction('GENERATE_DAILY_REVIEW', 'Daily_Review', dateKey, JSON.stringify({
    created: rows.length,
    skipped: skipped
  }));

  return {
    success: true,
    message: 'تم توليد مراجعة اليوم | جديد: ' + rows.length + ' | متروك: ' + skipped,
    created: rows.length,
    skipped: skipped
  };
}

function addDailyReview(data) {
  const access = requireDailyReviewAccess_();
  data = data || {};

  const dateKey = normalizeDailyReviewDate_(data.date);
  const employeeId = resolveDailyReviewEmployeeId_(data.employee_id, access.user, access.role);
  let finalStatus = String(data.final_status || '').trim();
  const approvalStatus = String(data.approval_status || '').trim() || (finalStatus ? 'مؤكد' : 'قيد المراجعة');
  const source = String(data.source || '').trim() || 'manual';
  const note = String(data.note || '').trim();

  if (approvalStatus === 'ملغي') {
    finalStatus = 'ملغي';
  }

  if (!finalStatus) {
    throw new Error('اختر الحالة النهائية.');
  }

  validateDailyReviewValues_(finalStatus, approvalStatus, source);

  const employee = getDailyReviewEmployeeScope_(access.user, access.role)
    .find(emp => emp.employee_id === employeeId);
  const sh = getDailyReviewSheet_();

  if (findDailyReviewRow_(sh, employeeId, dateKey)) {
    throw new Error('توجد مراجعة لهذا الموظف في هذا التاريخ.');
  }

  const ruleInfo = validateDailyReviewBusinessRules_(employeeId, dateKey, finalStatus, approvalStatus);
  const now = new Date();
  const reviewer = access.user.name || access.user.email || '';
  const reviewId = generateId('DR');
  const row = getFirstEmptyDataRow_(sh, 1);

  sh.getRange(row, 1, 1, 15).setValues([[
    reviewId,
    dateKey,
    employee.employee_id,
    employee.name,
    employee.team_id || '',
    employee.team_name || '',
    ruleInfo.rawStatus,
    finalStatus,
    source,
    approvalStatus,
    note,
    reviewer,
    now,
    approvalStatus === 'قيد المراجعة' ? '' : reviewer,
    approvalStatus === 'قيد المراجعة' ? '' : now
  ]]);

  logAction('ADD_DAILY_REVIEW', 'Daily_Review', reviewId, JSON.stringify({
    employee_id: employee.employee_id,
    date: dateKey,
    final_status: finalStatus,
    approval_status: approvalStatus
  }));

  return {
    success: true,
    message: 'تم حفظ مراجعة اليوم',
    review_id: reviewId
  };
}

function updateDailyReview(data) {
  const access = requireDailyReviewAccess_();
  data = data || {};

  const reviewId = String(data.review_id || '').trim();
  const approvalStatus = String(data.approval_status || '').trim() || 'مؤكد';
  const finalStatusInput = String(data.final_status || '').trim();
  const note = String(data.note || '').trim();

  if (!reviewId) {
    throw new Error('review_id مفقود.');
  }

  const finalStatus = approvalStatus === 'ملغي'
    ? 'ملغي'
    : finalStatusInput;

  if (approvalStatus === 'مؤكد' && !finalStatus) {
    throw new Error('اختر الحالة النهائية عند التأكيد.');
  }

  validateDailyReviewValues_(finalStatus, approvalStatus, 'manual');

  const sh = getDailyReviewSheet_();
  const row = findRowById_(sh, 1, reviewId);

  if (!row) {
    throw new Error('لم يتم العثور على مراجعة اليوم.');
  }

  const current = getDailyReviewByRow_(sh, row);

  if (!canAccessDailyReviewRow_(current, access.user, access.role)) {
    throw new Error('لا يمكنك تعديل مراجعة خارج نطاقك.');
  }

  validateDailyReviewBusinessRules_(current.employee_id, current.date, finalStatus, approvalStatus);

  const now = new Date();
  const reviewer = access.user.name || access.user.email || '';

  sh.getRange(row, 8, 1, 8).setValues([[
    finalStatus,
    current.source || 'manual',
    approvalStatus,
    note,
    current.created_by || '',
    current.created_at || '',
    approvalStatus === 'قيد المراجعة' ? '' : reviewer,
    approvalStatus === 'قيد المراجعة' ? '' : now
  ]]);

  logAction('UPDATE_DAILY_REVIEW', 'Daily_Review', reviewId, JSON.stringify({
    final_status: finalStatus,
    approval_status: approvalStatus
  }));

  return {
    success: true,
    message: 'تم تحديث مراجعة اليوم'
  };
}

function getDailyReviewsRecent(limit) {
  const access = requireDailyReviewAccess_();
  const sh = getDailyReviewSheet_();

  limit = Number(limit || 100);

  if (!sh || sh.getLastRow() < 2) return [];

  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 15).getDisplayValues()
    .map((row, index) => ({
      values: row,
      sheetRow: index + 2
    }))
    .filter(item => String(item.values[0] || '').trim() !== '')
    .map(item => getDailyReviewByRow_(sh, item.sheetRow))
    .filter(row => canAccessDailyReviewRow_(row, access.user, access.role));

  return rows.reverse().slice(0, limit);
}

function getDailyReviewsByDate(dateText) {
  const access = requireDailyReviewAccess_();
  const dateKey = normalizeDailyReviewDate_(dateText);
  const sh = getDailyReviewSheet_();

  if (!sh || sh.getLastRow() < 2) return [];

  return sh.getRange(2, 1, sh.getLastRow() - 1, 15).getDisplayValues()
    .map((row, index) => ({
      values: row,
      sheetRow: index + 2
    }))
    .filter(item => String(item.values[0] || '').trim() !== '')
    .map(item => getDailyReviewByRow_(sh, item.sheetRow))
    .filter(row => row.date === dateKey)
    .filter(row => canAccessDailyReviewRow_(row, access.user, access.role))
    .reverse();
}

function buildDailyReviewAnyMap_(startDate, endDate) {
  const ss = getSS_();
  const sh = ss.getSheetByName('Daily_Review');
  const map = {};

  if (!sh || sh.getLastRow() < 2) return map;

  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 15).getDisplayValues();

  rows.forEach(row => {
    const employeeId = String(row[2] || '').trim();
    const dateText = String(row[1] || '').trim();

    if (!employeeId || !dateText) return;

    const date = parseDateOnly_(dateText);

    if (date.getTime() < startDate.getTime()) return;
    if (date.getTime() > endDate.getTime()) return;

    map[employeeId + '|' + formatDateOnly_(date)] = true;
  });

  return map;
}

function buildDailyReviewMap_(startDate, endDate) {
  const ss = getSS_();
  const sh = ss.getSheetByName('Daily_Review');
  const map = {};

  if (!sh || sh.getLastRow() < 2) return map;

  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 15).getDisplayValues();

  rows.forEach(row => {
    const employeeId = String(row[2] || '').trim();
    const dateText = String(row[1] || '').trim();
    const approvalStatus = String(row[9] || '').trim();

    if (!employeeId || !dateText) return;
    if (!['مؤكد', 'قيد المراجعة'].includes(approvalStatus)) return;

    const date = parseDateOnly_(dateText);

    if (date.getTime() < startDate.getTime()) return;
    if (date.getTime() > endDate.getTime()) return;

    map[employeeId + '|' + formatDateOnly_(date)] = {
      review_id: row[0],
      date: formatDateOnly_(date),
      employee_id: employeeId,
      final_status: row[7],
      approval_status: approvalStatus,
      source: row[8],
      note: row[10]
    };
  });

  return map;
}
/*******************************
 * MONTHLY ATTENDANCE REPORT
 *******************************/

function getMonthlyAttendanceReport(yearMonth) {
  setupLeavesSheet();

  const access = requireAttendanceAccess_();

  const user = access.user;
  const role = access.role;

  const period = getMonthPeriod_(yearMonth);

  const today = parseDateOnly_(formatDateOnly_(new Date()));
  const reportEndDate = period.end.getTime() > today.getTime()
    ? today
    : period.end;

  const attendanceMap = buildAttendanceMap_(period.start, reportEndDate);
  const approvedLeaveMap = buildApprovedLeaveMap_(period.start, reportEndDate);
  const dailyReviewMap = buildDailyReviewMap_(period.start, reportEndDate);

  let employees = getEmployees()
    .filter(emp => emp.status === 'نشط');

  if (role === 'Employee') {
    employees = employees.filter(emp => emp.employee_id === user.employee_id);
  }

  if (role === 'Supervisor') {
    const allowedTeamIds = getSupervisorTeamIds_(user);
    employees = employees.filter(emp => allowedTeamIds.includes(emp.team_id));
  }

  const rows = employees.map(emp => {
    let requiredDays = 0;
    let presentDays = 0;
    let leaveDays = 0;
    let absentDays = 0;
    let pendingReviewDays = 0;

    const absentDates = [];
    const leaveDates = [];
    const pendingReviewDates = [];

    let employeeStartDate = null;

    if (emp.start_date) {
      employeeStartDate = parseDateOnly_(emp.start_date);
    }

    for (
      let date = new Date(period.start);
      date.getTime() <= reportEndDate.getTime();
      date = addDays_(date, 1)
    ) {
      if (employeeStartDate && date.getTime() < employeeStartDate.getTime()) {
        continue;
      }

      if (isWeeklyOffDay_(date)) {
        continue;
      }

      const dateKey = formatDateOnly_(date);
      const attendanceKey = emp.employee_id + '|' + dateKey;

      requiredDays++;

      if (approvedLeaveMap[attendanceKey]) {
        leaveDays++;
        leaveDates.push(dateKey);
        continue;
      }

      if (attendanceMap[attendanceKey]) {
        presentDays++;
        continue;
      }

      const dailyReview = dailyReviewMap[attendanceKey];

      if (dailyReview && dailyReview.approval_status === 'مؤكد') {
        const finalStatus = String(dailyReview.final_status || '').trim();

        if (isDailyReviewPresentStatus_(finalStatus)) {
          presentDays++;
          continue;
        }

        if (finalStatus === 'إجازة') {
          leaveDays++;
          leaveDates.push(dateKey);
          continue;
        }

        if (isDailyReviewAbsenceStatus_(finalStatus)) {
          absentDays++;
          absentDates.push(dateKey);
          continue;
        }

        continue;
      }

      if (dailyReview && dailyReview.approval_status === 'قيد المراجعة') {
        pendingReviewDays++;
        pendingReviewDates.push(dateKey);
        continue;
      }

      pendingReviewDays++;
      pendingReviewDates.push(dateKey);
    }

    return {
      employee_id: emp.employee_id,
      employee_name: emp.name,
      team_id: emp.team_id,
      team_name: emp.team_name,
      job: emp.job,
      start_date: emp.start_date,
      required_days: requiredDays,
      present_days: presentDays,
      leave_days: leaveDays,
      absent_days: absentDays,
      pending_review_days: pendingReviewDays,
      absent_dates: absentDates.join('، '),
      pending_review_dates: pendingReviewDates.join('، '),
      leave_dates: leaveDates.join('، ')
    };
  });

  const totals = {
    employees_count: rows.length,
    required_days: rows.reduce((sum, row) => sum + row.required_days, 0),
    present_days: rows.reduce((sum, row) => sum + row.present_days, 0),
    leave_days: rows.reduce((sum, row) => sum + row.leave_days, 0),
    absent_days: rows.reduce((sum, row) => sum + row.absent_days, 0),
    pending_review_days: rows.reduce((sum, row) => sum + row.pending_review_days, 0)
  };

  return {
    month: period.month,
    start_date: formatDateOnly_(period.start),
    end_date: formatDateOnly_(reportEndDate),
    weekly_off: 'لا توجد عطلة أسبوعية ثابتة',
    totals: totals,
    rows: rows
  };
}

function getMonthPeriod_(yearMonth) {
  let value = String(yearMonth || '').trim();

  if (!value) {
    value = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy/MM');
  }

  value = value.replace('-', '/');

  const parts = value.split('/').map(Number);

  if (parts.length < 2 || !parts[0] || !parts[1]) {
    throw new Error('صيغة الشهر غير صحيحة. استخدم 2026/06');
  }

  const year = parts[0];
  const month = parts[1];

  const start = new Date(year, month - 1, 1);
  const end = new Date(year, month, 0);

  return {
    month: Utilities.formatDate(start, Session.getScriptTimeZone(), 'yyyy/MM'),
    start: start,
    end: end
  };
}

function buildAttendanceMap_(startDate, endDate) {
  const ss = getSS_();
  const sh = ss.getSheetByName('Attendance');

  const map = {};

  if (!sh || sh.getLastRow() < 2) return map;

  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 15).getDisplayValues();

  rows.forEach(row => {
    const employeeId = String(row[1] || '').trim();
    const dateText = String(row[5] || '').trim();

    if (!employeeId || !dateText) return;

    const date = parseDateOnly_(dateText);

    if (date.getTime() < startDate.getTime()) return;
    if (date.getTime() > endDate.getTime()) return;

    const key = employeeId + '|' + formatDateOnly_(date);
    map[key] = true;
  });

  return map;
}

function buildApprovedLeaveMap_(startDate, endDate) {
  setupLeavesSheet();

  const ss = getSS_();
  const sh = ss.getSheetByName('Leaves');

  const map = {};

  if (!sh || sh.getLastRow() < 2) return map;

  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 15).getDisplayValues();

  rows.forEach(row => {
    const employeeId = String(row[1] || '').trim();
    const leaveStartText = String(row[6] || '').trim();
    const leaveEndText = String(row[7] || '').trim();
    const status = String(row[9] || '').trim();

    if (!employeeId || !leaveStartText || !leaveEndText) return;
    if (status !== 'مقبولة') return;

    const leaveStart = parseDateOnly_(leaveStartText);
    const leaveEnd = parseDateOnly_(leaveEndText);

    for (
      let date = new Date(leaveStart);
      date.getTime() <= leaveEnd.getTime();
      date = addDays_(date, 1)
    ) {
      if (date.getTime() < startDate.getTime()) continue;
      if (date.getTime() > endDate.getTime()) continue;
      if (isWeeklyOffDay_(date)) continue;

      const key = employeeId + '|' + formatDateOnly_(date);
      map[key] = true;
    }
  });

  return map;
}

function isWeeklyOffDay_(date) {
  return false;
}

function addDays_(date, days) {
  const result = new Date(date);
  result.setDate(result.getDate() + days);
  return result;
}
