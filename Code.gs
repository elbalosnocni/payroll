const CONFIG = {
  SPREADSHEET_ID: '1Y-f3xSzwrV2ycBnzThlrtgcOcHD2Z4iqLKqqTyVFejM',

  SESSION_SECONDS: 1800,

  // Gia tri MAC DINH cua cac nut bat/tat trong trang Admin > "Cai dat Gmail".
  // Sau khi Admin luu, gia tri that duoc giu trong Script Properties (PAYROLL_SETTINGS_V1).
  DEFAULT_SETTINGS: {
    emailRequestEnabled: true,  // true: nhac nhan vien cung cap Gmail; false: khong hoi Gmail
    emailAllowSkip: true        // true: nhan vien duoc bo qua, van xem luong
  },

  // Gioi han OTP theo tung nhan vien, tinh theo ngay (gio Asia/Ho_Chi_Minh).
  EMAIL_VERIFY_OTP_PER_DAY: 1,       // OTP xac minh / doi Gmail: 1 lan/ngay
  RESET_OTP_PER_DAY: 3,              // OTP quen mat khau: toi da 3 lan/ngay
  EMAIL_SAVE_PER_DAY: 10,            // so lan luu/sua Gmail nhap tam moi ngay (khong ton mail)
  VERIFY_OTP_TTL_SECONDS: 1800,      // OTP xac minh Gmail co hieu luc 30 phut (OTP quen mat khau van 5 phut)
  EMAIL_VERIFY_QUOTA_RESERVE: 20,    // quota mail con <= so nay: tam dung OTP xac minh, de danh cho quen mat khau

  SYNC_API_KEY: 'TRUONGCONGVU_SALARYSLIP_1988_Elbalosnocni',

  SETUP_KEY: '1235678',

  DEFAULT_ADMIN_USERNAME: 'admin',

  DEFAULT_ADMIN_PASSWORD: 'Admin@123456',

  TIMEZONE: 'Asia/Ho_Chi_Minh',

  SHEETS: {
    EMPLOYEES: 'Employees',
    PAYROLL: 'Payroll',
    ADMINS: 'Admins',
    SESSIONS: 'Sessions',
    AUDIT: 'AuditLogs',
    SYNC: 'SyncStatus',
    EMPLOYEE_CODE_HISTORY: 'EmployeeCodeHistory'
  }
};

const EMPLOYEE_HEADERS = [
  'EmployeeCode',
  'FullName',
  'CitizenID',
  'Department',
  'Section',
  'Position',
  'PasswordHash',
  'PasswordSalt',
  'MustChangePassword',
  'Active',
  'UpdatedAt',
  'PhoneNumber',
  'Email',
  'EmailVerified',
  'EmailUpdatedAt'
];

const PAYROLL_HEADERS = [
  'EmployeeCode',
  'FullName',
  'CitizenID',
  'Department',
  'Section',
  'Position',
  'SalaryMonth',

  'BasicSalary',
  'WorkingDays',
  'HolidayDays',
  'PaidLeaveDays',
  'UnpaidLeaveDays',

  'OvertimeHours',
  'HolidayWorkHours',
  'HolidayOvertimeHours',

  'MinimumRegionalLeaveDays',
  'NightHolidayOvertimeHours',
  'NightOvertimeHours',

  'HolidayWorkDayHours',
  'HolidayOvertimeDayHours',
  'NightShiftDays',

  'OtherMoney',
  'DisciplinaryMoney',
  'Loyalty2Years',
  'Loyalty5Years',
  'Loyalty10Years',
  'HousingAllowance',
  'TransportationAllowance',
  'AttendanceBonus',
  'SeveranceAndUnusedLeave',

  'MonthlySalary',
  'OvertimeSalary',
  'CommissionAndOverTargetBonus',
  'OtherIncome',

  'OtherDeductions',
  'AdvancePayment',

  'SocialInsurance',
  'HealthInsurance',
  'UnemploymentInsurance',
  'PersonalIncomeTax',

  'GrossIncome',
  'NetSalary',
  'NightHolidayOvertimeDayHours',

  'UpdatedAt'
];

const ADMIN_HEADERS = [
  'Username',
  'PasswordHash',
  'PasswordSalt',
  'Active',
  'UpdatedAt'
];

const SESSION_HEADERS = [
  'Token',
  'Username',
  'Role',
  'CitizenID',
  'CreatedAt',
  'ExpiresAt',
  'Active'
];

const EMPLOYEE_CODE_HISTORY_HEADERS = ['CitizenID', 'EmployeeCode', 'UpdatedAt'];

const AUDIT_HEADERS = [
  'Timestamp',
  'Username',
  'Role',
  'Action',
  'Target',
  'IP',
  'Details'
];

const SYNC_HEADERS = [
  'Timestamp',
  'Status',
  'Month',
  'SnackFile',
  'FlexibleFile',
  'EmployeeCount',
  'PayrollCount',
  'Message'
];

function doGet(e) {
  return jsonResponse_({
    success: true,
    service: 'Internal Payroll API',
    version: '1.2.0',
    timestamp: nowString_()
  });
}

function doPost(e) {
  try {
    const body = parseRequest_(e);

    const action = String(body.action || '').trim();

    if (!action) {
      return jsonResponse_({
        success: false,
        error: 'ACTION_REQUIRED'
      });
    }

    switch (action) {
      case 'login':
        return jsonResponse_(login_(body));

      case 'changePassword':
        return jsonResponse_(changePassword_(body));

      case 'saveEmployeeEmail':
        return jsonResponse_(saveEmployeeEmail_(body));

      case 'requestEmailRegistrationOtp':
        return jsonResponse_(requestEmailRegistrationOtp_(body));

      case 'verifyEmailRegistrationOtp':
        return jsonResponse_(verifyEmailRegistrationOtp_(body));

      case 'requestEmailChangeOtp':
        return jsonResponse_(requestEmailChangeOtp_(body));

      case 'verifyEmailChangeOtp':
        return jsonResponse_(verifyEmailChangeOtp_(body));

      case 'requestEmailPasswordResetOtp':
        return jsonResponse_(requestEmailPasswordResetOtp_(body));

      case 'verifyEmailPasswordResetOtp':
        return jsonResponse_(verifyEmailPasswordResetOtp_(body));

      case 'verifyHrFirstRecovery':
        return jsonResponse_(verifyHrFirstRecovery_(body));

      case 'requestPasswordResetOtp':
        return jsonResponse_(requestPasswordResetOtp_(body));

      case 'verifyPasswordResetOtp':
        return jsonResponse_(verifyPasswordResetOtp_(body));

      case 'getPayroll':
        return jsonResponse_(getPayroll_(body));

      case 'logout':
        return jsonResponse_(logout_(body));

      case 'adminLogin':
        return jsonResponse_(adminLogin_(body));

      case 'adminEmployees':
        return jsonResponse_(adminEmployees_(body));

      case 'adminSearchEmployees':
        return jsonResponse_(adminSearchEmployees_(body));

      case 'adminResetPassword':
        return jsonResponse_(adminResetPassword_(body));

      case 'adminAuditLogs':
        return jsonResponse_(adminAuditLogs_(body));

      case 'adminGetSettings':
        return jsonResponse_(adminGetSettings_(body));

      case 'adminSetSettings':
        return jsonResponse_(adminSetSettings_(body));

      case 'adminEmailReport':
        return jsonResponse_(adminEmailReport_(body));

      case 'adminApproveFirstRecovery':
        return jsonResponse_(adminApproveFirstRecovery_(body));

      case 'adminVerifyEmailChange':
        return jsonResponse_(adminVerifyEmailChange_(body));

      case 'adminSyncStatus':
        return jsonResponse_(adminSyncStatus_(body));

      case 'syncPayroll':
        return jsonResponse_(syncPayroll_(body));

      case 'setup':
        return jsonResponse_(setup_(body));

      default:
        return jsonResponse_({
          success: false,
          error: 'UNKNOWN_ACTION'
        });
    }
  } catch (error) {
    console.error(error);

    return jsonResponse_({
      success: false,
      error: 'SERVER_ERROR',
      message: String(error.message || error)
    });
  }
}

function setup_(body) {
  if (String(body.setupKey || '') !== CONFIG.SETUP_KEY) {
    return {
      success: false,
      error: 'INVALID_SETUP_KEY'
    };
  }

  ensureSystem_();

  const sheet = getSheet_(CONFIG.SHEETS.ADMINS);

  const values = sheet.getDataRange().getValues();

  let exists = false;

  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]).trim() === CONFIG.DEFAULT_ADMIN_USERNAME) {
      exists = true;
      break;
    }
  }

  if (!exists) {
    const passwordData = createPasswordHash_(
      CONFIG.DEFAULT_ADMIN_PASSWORD
    );

    sheet.appendRow([
      CONFIG.DEFAULT_ADMIN_USERNAME,
      passwordData.hash,
      passwordData.salt,
      true,
      nowString_()
    ]);
  }

  writeAudit_(
    CONFIG.DEFAULT_ADMIN_USERNAME,
    'ADMIN',
    'SYSTEM_SETUP',
    '',
    '',
    'System initialized'
  );

  return {
    success: true,
    message: 'SYSTEM_READY',
    adminUsername: CONFIG.DEFAULT_ADMIN_USERNAME
  };
}

function ensureSystem_() {
  // Chi khoi tao/kiem tra cac sheet mot lan moi 6 gio de moi request khong ton them nhieu giay.
  const sysCache = CacheService.getScriptCache();
  if (sysCache.get('ensure_system_ok_v5')) return;
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);

  const employeeSheet = ensureSheet_(ss, CONFIG.SHEETS.EMPLOYEES, EMPLOYEE_HEADERS);
  // Keep phone numbers as text so the leading zero is never lost.
  employeeSheet.getRange(2, 12, Math.max(1, employeeSheet.getMaxRows() - 1), 1).setNumberFormat('@');
  employeeSheet.getRange(2, 13, Math.max(1, employeeSheet.getMaxRows() - 1), 1).setNumberFormat('@');
  ensureSheet_(ss, CONFIG.SHEETS.PAYROLL, PAYROLL_HEADERS);
  const adminSheet = ensureSheet_(ss, CONFIG.SHEETS.ADMINS, ADMIN_HEADERS);
  ensureSheet_(ss, CONFIG.SHEETS.SESSIONS, SESSION_HEADERS);
  ensureSheet_(ss, CONFIG.SHEETS.AUDIT, AUDIT_HEADERS);
  ensureSheet_(ss, CONFIG.SHEETS.SYNC, SYNC_HEADERS);
  ensureSheet_(ss, CONFIG.SHEETS.EMPLOYEE_CODE_HISTORY, EMPLOYEE_CODE_HISTORY_HEADERS);

  // Tự khởi tạo tài khoản Admin mặc định nếu sheet Admins chưa có.
  // Việc này giúp Admin đăng nhập ngay cả khi chưa chạy setup() thủ công.
  const adminLastRow = adminSheet.getLastRow();
  let adminExists = false;

  if (adminLastRow > 1) {
    const adminValues = adminSheet
      .getRange(2, 1, adminLastRow - 1, ADMIN_HEADERS.length)
      .getValues();

    adminExists = adminValues.some(function(row) {
      return String(row[0] || '').trim() === CONFIG.DEFAULT_ADMIN_USERNAME;
    });
  }

  if (!adminExists) {
    const passwordData = createPasswordHash_(CONFIG.DEFAULT_ADMIN_PASSWORD);

    adminSheet.appendRow([
      CONFIG.DEFAULT_ADMIN_USERNAME,
      passwordData.hash,
      passwordData.salt,
      true,
      nowString_()
    ]);
  }
  cleanupOtpQuota_();
  sysCache.put('ensure_system_ok_v5', '1', 21600);
}

function ensureSheet_(ss, name, headers) {
  let sheet = ss.getSheetByName(name);

  if (!sheet) {
    sheet = ss.insertSheet(name);
  }

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
  } else {
    const current = sheet
      .getRange(1, 1, 1, headers.length)
      .getValues()[0];

    let changed = false;

    for (let i = 0; i < headers.length; i++) {
      if (String(current[i] || '') !== headers[i]) {
        changed = true;
        break;
      }
    }

    if (changed) {
      sheet
        .getRange(1, 1, 1, headers.length)
        .setValues([headers]);
    }
  }

  return sheet;
}

function login_(body) {
  ensureSystem_();

  const citizenID = normalizeCitizenID_(body.citizenID);
  const password = String(body.password || '');

  if (!citizenID || !password) {
    return {
      success: false,
      error: 'INVALID_LOGIN'
    };
  }

  const employee = findEmployeeByCitizenID_(citizenID);

  if (!employee || !employee.active) {
    writeAudit_(
      citizenID,
      'EMPLOYEE',
      'LOGIN_FAILED',
      citizenID,
      '',
      'Employee not found or inactive'
    );

    return {
      success: false,
      error: 'INVALID_LOGIN'
    };
  }

  const valid = verifyPassword_(
    password,
    employee.passwordHash,
    employee.passwordSalt
  );

  if (!valid) {
    writeAudit_(
      employee.employeeCode,
      'EMPLOYEE',
      'LOGIN_FAILED',
      employee.employeeCode,
      '',
      'Invalid password'
    );

    return {
      success: false,
      error: 'INVALID_LOGIN'
    };
  }

  const token = createSession_(
    employee.citizenID,
    'EMPLOYEE'
  );

  writeAudit_(
    employee.employeeCode,
    'EMPLOYEE',
    'LOGIN',
    employee.employeeCode,
    '',
    'Employee login'
  );

  const settings = getSettings_();
  // Chi chan xem luong khi Admin BAT yeu cau Gmail, TAT cho bo qua, va nhan vien chua nhap Gmail.
  // Gmail chua xac minh OTP van duoc xem luong.
  const emailGate = settings.emailRequestEnabled && !settings.emailAllowSkip && !employee.email;

  const response = {
    success: true,
    token: token,
    mustChangePassword: employee.mustChangePassword,
    employee: {
      employeeCode: employee.employeeCode,
      fullName: employee.fullName,
      citizenID: employee.citizenID,
      email: employee.email || '',
      emailVerified: !!employee.emailVerified,
      department: employee.department,
      section: employee.section,
      position: employee.position
    },
    emailState: emailClientState_(employee, settings)
  };

  if (!employee.mustChangePassword && !emailGate) {
    const payrolls = getPayrollHistoryForEmployee_(
      employee.citizenID, employee.employeeCode
    );
    response.payrolls = payrolls;
    response.payroll = payrolls.length ? payrolls[0] : null;
  }

  return response;
}


function normalizeEmail_(value) {
  return String(value || '').trim().toLowerCase();
}

function validEmail_(email) {
  return /^[A-Z0-9._%+-]+@gmail\.com$/i.test(email) && email.length <= 254;
}

function emailOtpKey_(purpose, citizenID) {
  return 'mail_' + purpose + '_' + digestKey_(citizenID);
}

// ===========================================================================
// CAI DAT ADMIN (bat/tat yeu cau Gmail) - luu trong Script Properties
// ===========================================================================
const SETTINGS_PROPERTY = 'PAYROLL_SETTINGS_V1';

function getSettings_() {
  let saved = {};
  try {
    saved = JSON.parse(
      PropertiesService.getScriptProperties().getProperty(SETTINGS_PROPERTY) || '{}'
    ) || {};
  } catch (err) {
    saved = {};
  }
  const d = CONFIG.DEFAULT_SETTINGS;
  return {
    emailRequestEnabled: typeof saved.emailRequestEnabled === 'boolean'
      ? saved.emailRequestEnabled : d.emailRequestEnabled,
    emailAllowSkip: typeof saved.emailAllowSkip === 'boolean'
      ? saved.emailAllowSkip : d.emailAllowSkip
  };
}

function adminGetSettings_(body) {
  const session = requireAdminSession_(body.token);
  if (!session) return { success: false, error: 'UNAUTHORIZED' };
  return { success: true, settings: getSettings_(), stats: getOtpStats_() };
}

function adminSetSettings_(body) {
  const session = requireAdminSession_(body.token);
  if (!session) return { success: false, error: 'UNAUTHORIZED' };
  const current = getSettings_();
  const next = {
    emailRequestEnabled: typeof body.emailRequestEnabled === 'boolean'
      ? body.emailRequestEnabled : current.emailRequestEnabled,
    emailAllowSkip: typeof body.emailAllowSkip === 'boolean'
      ? body.emailAllowSkip : current.emailAllowSkip
  };
  PropertiesService.getScriptProperties()
    .setProperty(SETTINGS_PROPERTY, JSON.stringify(next));
  writeAudit_(
    session.username, 'ADMIN', 'SETTINGS_UPDATED', '', '',
    'emailRequestEnabled=' + next.emailRequestEnabled +
    '; emailAllowSkip=' + next.emailAllowSkip
  );
  return { success: true, settings: next, stats: getOtpStats_() };
}

// ===========================================================================
// GIOI HAN OTP THEO NGAY (ben vung, khong phu thuoc CacheService)
// Moi nhan vien: VERIFY (xac minh/doi Gmail) toi da CONFIG.EMAIL_VERIFY_OTP_PER_DAY
// lan/ngay, RESET (quen mat khau) toi da CONFIG.RESET_OTP_PER_DAY lan/ngay.
// ===========================================================================
function todayKey_() {
  return Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd');
}

function otpBucket_(purpose) {
  return purpose === 'PASSWORD_RESET' ? 'RESET' : 'VERIFY';
}

function otpDailyLimit_(bucket) {
  return bucket === 'RESET' ? CONFIG.RESET_OTP_PER_DAY : CONFIG.EMAIL_VERIFY_OTP_PER_DAY;
}

function otpTtlSeconds_(purpose) {
  return purpose === 'PASSWORD_RESET' ? 300 : CONFIG.VERIFY_OTP_TTL_SECONDS;
}

function otpSlotKey_(bucket, citizenID) {
  return 'otpq_' + bucket + '_' + digestKey_(citizenID).slice(0, 22);
}

function peekOtpCount_(bucket, citizenID) {
  const raw = PropertiesService.getScriptProperties()
    .getProperty(otpSlotKey_(bucket, citizenID)) || '';
  const parts = raw.split('|');
  return parts[0] === todayKey_() ? Number(parts[1] || 0) : 0;
}

// Giu cho truoc khi gui mail (trong lock) de 2 yeu cau dong thoi khong cung vuot gioi han.
function reserveOtpSlot_(bucket, citizenID, limit) {
  const props = PropertiesService.getScriptProperties();
  const key = otpSlotKey_(bucket, citizenID);
  const today = todayKey_();
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
  } catch (err) {
    return { ok: false, busy: true };
  }
  try {
    const parts = String(props.getProperty(key) || '').split('|');
    const used = parts[0] === today ? Number(parts[1] || 0) : 0;
    if (used >= limit) return { ok: false, used: used };
    props.setProperty(key, today + '|' + (used + 1));
    return { ok: true, key: key, today: today };
  } finally {
    lock.releaseLock();
  }
}

// Hoan lai luot neu gui mail that bai (loi he thong khong tinh vao han muc cua nhan vien).
function releaseOtpSlot_(slot) {
  if (!slot || !slot.ok) return;
  const props = PropertiesService.getScriptProperties();
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
  } catch (err) {
    return;
  }
  try {
    const parts = String(props.getProperty(slot.key) || '').split('|');
    if (parts[0] !== slot.today) return;
    const remaining = Math.max(0, Number(parts[1] || 0) - 1);
    if (remaining <= 0) props.deleteProperty(slot.key);
    else props.setProperty(slot.key, slot.today + '|' + remaining);
  } finally {
    lock.releaseLock();
  }
}

// Xoa bo dem cua cac ngay truoc (goi tu ensureSystem_ moi ~6 gio).
function cleanupOtpQuota_() {
  const props = PropertiesService.getScriptProperties();
  const today = todayKey_();
  const all = props.getProperties();
  Object.keys(all).forEach(function(key) {
    if (key.indexOf('otpq_') === 0 && String(all[key]).split('|')[0] !== today) {
      props.deleteProperty(key);
    }
  });
}

function getOtpStats_() {
  let quota = null;
  try { quota = MailApp.getRemainingDailyQuota(); } catch (err) { quota = null; }
  const today = todayKey_();
  const all = PropertiesService.getScriptProperties().getProperties();
  let verify = 0;
  let reset = 0;
  Object.keys(all).forEach(function(key) {
    if (key.indexOf('otpq_') !== 0) return;
    const parts = String(all[key]).split('|');
    if (parts[0] !== today) return;
    const n = Number(parts[1] || 0);
    if (key.indexOf('otpq_VERIFY_') === 0) verify += n;
    else if (key.indexOf('otpq_RESET_') === 0) reset += n;
  });
  return {
    date: today,
    mailQuotaRemaining: quota,
    verifyOtpSentToday: verify,
    resetOtpSentToday: reset,
    verifyOtpPerDay: CONFIG.EMAIL_VERIFY_OTP_PER_DAY,
    resetOtpPerDay: CONFIG.RESET_OTP_PER_DAY,
    quotaReserve: CONFIG.EMAIL_VERIFY_QUOTA_RESERVE
  };
}

// ===========================================================================
// TRANG THAI GMAIL TRA VE CHO GIAO DIEN NHAN VIEN
// ===========================================================================
function pendingKey_(purpose, citizenID) {
  return emailOtpKey_('pending_' + purpose, citizenID);
}

// Neu client mat challengeId (tai lai trang), lay lai OTP dang cho theo CitizenID.
function resolveChallengeId_(challengeId, purpose, citizenID) {
  const given = String(challengeId || '').trim();
  if (given) return given;
  return CacheService.getScriptCache().get(pendingKey_(purpose, citizenID)) || '';
}

function emailClientState_(employee, settings) {
  const s = settings || getSettings_();
  const cache = CacheService.getScriptCache();
  return {
    enabled: s.emailRequestEnabled,
    allowSkip: s.emailAllowSkip,
    email: employee.email || '',
    emailVerified: !!employee.emailVerified,
    promptNeeded: s.emailRequestEnabled && !employee.email,
    otp: {
      sentToday: peekOtpCount_('VERIFY', employee.citizenID) >= CONFIG.EMAIL_VERIFY_OTP_PER_DAY,
      pendingRegister: !!cache.get(pendingKey_('EMAIL_REGISTER', employee.citizenID)),
      pendingChange: !!cache.get(pendingKey_('EMAIL_CHANGE', employee.citizenID)),
      perDay: CONFIG.EMAIL_VERIFY_OTP_PER_DAY,
      ttlMinutes: Math.round(CONFIG.VERIFY_OTP_TTL_SECONDS / 60)
    }
  };
}

// ===========================================================================
// GUI OTP QUA EMAIL
// ===========================================================================
function sendEmailOtp_(employee, email, purpose) {
  const cache = CacheService.getScriptCache();
  const bucket = otpBucket_(purpose);
  const limit = otpDailyLimit_(bucket);
  const ttl = otpTtlSeconds_(purpose);
  const pendKey = pendingKey_(purpose, employee.citizenID);
  const throttleKey = emailOtpKey_('throttle_' + purpose, employee.citizenID);

  if (cache.get(throttleKey)) return { success: false, error: 'OTP_RATE_LIMITED' };

  // 1) Het luot trong ngay -> khong gui them; bao cho UI biet con OTP dang cho hay khong.
  if (peekOtpCount_(bucket, employee.citizenID) >= limit) {
    return {
      success: false,
      error: 'OTP_DAILY_LIMIT',
      pending: !!cache.get(pendKey),
      maskedEmail: maskEmail_(email)
    };
  }

  // 2) Kiem tra quota mail con lai. Giu lai mot phan quota cho OTP quen mat khau.
  try {
    const remaining = Number(MailApp.getRemainingDailyQuota());
    if (!isNaN(remaining)) {
      if (remaining <= 0) {
        console.error('Email OTP blocked: MailApp daily recipient quota is exhausted.');
        return { success: false, error: 'OTP_QUOTA_EXCEEDED' };
      }
      if (bucket === 'VERIFY' && remaining <= CONFIG.EMAIL_VERIFY_QUOTA_RESERVE) {
        return { success: false, error: 'OTP_QUOTA_RESERVED' };
      }
    }
  } catch (quotaErr) {
    console.error('Cannot inspect MailApp quota: ' + String(quotaErr));
    // Tiep tuc thu gui; loi quyen se duoc phan loai o catch ben duoi.
  }

  // 3) Giu luot (atomic) roi moi gui.
  const slot = reserveOtpSlot_(bucket, employee.citizenID, limit);
  if (!slot.ok) {
    if (slot.busy) return { success: false, error: 'SERVER_BUSY' };
    return {
      success: false,
      error: 'OTP_DAILY_LIMIT',
      pending: !!cache.get(pendKey),
      maskedEmail: maskEmail_(email)
    };
  }

  const otpSeed = parseInt(Utilities.getUuid().replace(/-/g, '').slice(0, 8), 16) || 0;
  const otp = String(100000 + (otpSeed % 900000));
  const challengeId = Utilities.getUuid().replace(/-/g, '');
  const salt = Utilities.getUuid();
  const otpHash = digestKey_(salt + ':' + otp);
  const minutes = Math.round(ttl / 60);
  const purposeText = purpose === 'PASSWORD_RESET' ? 'khôi phục mật khẩu' :
    purpose === 'EMAIL_CHANGE' ? 'xác minh thay đổi Gmail' : 'xác minh Gmail';
  const subject = 'Mã xác thực ' + otp + ' - Tra cứu lương nội bộ';
  const body = 'Xin chào ' + employee.fullName + ',\n\n' +
    'Mã OTP ' + purposeText + ' của bạn là: ' + otp + '\n' +
    'Mã có hiệu lực trong ' + minutes + ' phút. Không chia sẻ mã này với bất kỳ ai.\n\n' +
    'Nếu bạn không thực hiện yêu cầu này, hãy bỏ qua email.\n\n' +
    'Bộ phận Nhân sự - Tra cứu lương nội bộ';

  try {
    MailApp.sendEmail({
      to: email,
      subject: subject,
      body: body,
      name: 'Nhân sự - Tra cứu lương nội bộ'
    });
  } catch (err) {
    releaseOtpSlot_(slot); // loi gui mail khong lam mat luot cua nhan vien
    const detail = String(err && err.message ? err.message : err);
    console.error('Email OTP send failed [' + purpose + '] to ' + maskEmail_(email) + ': ' + detail);
    if (/authorization|authoriz|permission|scope|consent/i.test(detail)) {
      return { success: false, error: 'OTP_AUTH_REQUIRED' };
    }
    if (/quota|daily limit|too many times|service invoked too many times/i.test(detail)) {
      return { success: false, error: 'OTP_QUOTA_EXCEEDED' };
    }
    if (/invalid email|recipient|address/i.test(detail)) {
      return { success: false, error: 'OTP_RECIPIENT_INVALID' };
    }
    return { success: false, error: 'OTP_SEND_FAILED' };
  }

  cache.put('email_challenge_' + challengeId, JSON.stringify({
    citizenID: employee.citizenID, email: email, purpose: purpose,
    salt: salt, otpHash: otpHash, attempts: 0, createdAt: Date.now(), ttl: ttl
  }), ttl);
  cache.put(pendKey, challengeId, ttl);
  cache.put(throttleKey, '1', 60);
  writeAudit_(employee.citizenID, 'EMPLOYEE', purpose + '_OTP_SENT', employee.citizenID, '',
    'OTP sent to masked email ' + maskEmail_(email));
  return {
    success: true,
    challengeId: challengeId,
    expiresIn: ttl,
    resendAfter: 60,
    maskedEmail: maskEmail_(email)
  };
}


/**
 * Chay thu cong trong Apps Script Editor bang tai khoan so huu he thong.
 * Lan chay dau tien se yeu cau cap quyen gui email.
 * Xem Execution log de biet quota va ket qua.
 */
function diagnoseGmailOtpService() {
  const quota = MailApp.getRemainingDailyQuota();
  const accountEmail = Session.getEffectiveUser().getEmail();
  const result = {
    mailServiceAvailable: true,
    remainingDailyRecipients: quota,
    effectiveUser: accountEmail || '(khong hien thi email)',
    settings: getSettings_(),
    otpStats: getOtpStats_(),
    checkedAt: new Date().toISOString()
  };
  console.log('GMAIL_OTP_DIAGNOSTIC: ' + JSON.stringify(result));
  return result;
}

function maskEmail_(email) {
  const parts = String(email || '').split('@');
  if (parts.length !== 2) return '';
  const name = parts[0];
  return (name.length <= 2 ? name.charAt(0) + '*' : name.slice(0, 2) + '***') + '@' + parts[1];
}

function consumeEmailOtp_(challengeId, otp, purpose) {
  const cache = CacheService.getScriptCache();
  const id = String(challengeId || '');
  if (!id) return { error: 'OTP_EXPIRED' };
  const key = 'email_challenge_' + id;
  const raw = cache.get(key);
  if (!raw) return { error: 'OTP_EXPIRED' };
  const challenge = JSON.parse(raw);
  const ttlMs = Number(challenge.ttl || 300) * 1000;
  const pendKey = pendingKey_(challenge.purpose, challenge.citizenID);
  const elapsed = Date.now() - Number(challenge.createdAt || 0);
  if (!challenge.createdAt || elapsed > ttlMs) {
    cache.remove(key);
    cache.remove(pendKey);
    return { error: 'OTP_EXPIRED' };
  }
  if (challenge.purpose !== purpose) return { error: 'OTP_INVALID' };
  challenge.attempts = Number(challenge.attempts || 0) + 1;
  if (challenge.attempts > 5) {
    cache.remove(key);
    cache.remove(pendKey);
    return { error: 'OTP_TOO_MANY_ATTEMPTS' };
  }
  if (digestKey_(challenge.salt + ':' + String(otp || '').trim()) !== challenge.otpHash) {
    cache.put(key, JSON.stringify(challenge), Math.max(1, Math.ceil((ttlMs - elapsed) / 1000)));
    writeAudit_(challenge.citizenID, 'EMPLOYEE', challenge.purpose + '_OTP_FAILED', challenge.citizenID, '', 'Invalid email OTP attempt ' + challenge.attempts);
    return { error: 'OTP_INVALID' };
  }
  cache.remove(key);
  cache.remove(pendKey);
  return { challenge: challenge };
}

// verifiedOnly = true: chi coi la "da co chu" khi Gmail do da duoc xac minh bang OTP.
// Gmail nhap tam (chua xac minh) khong chan nguoi khac, tranh bi chiem dung Gmail.
function findEmailOwner_(email, exceptCitizenID, verifiedOnly) {
  const sheet = getSheet_(CONFIG.SHEETS.EMPLOYEES);
  const last = sheet.getLastRow();
  if (last <= 1) return null;
  // Chi doc cot C..N (CitizenID ... EmailVerified) thay vi ca bang.
  const rows = sheet.getRange(2, 3, last - 1, 12).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (normalizeEmail_(rows[i][10]) !== email) continue;
    const owner = normalizeCitizenID_(rows[i][0]);
    if (owner === exceptCitizenID) continue;
    const verified = rows[i][11] === true || String(rows[i][11]).toLowerCase() === 'true';
    if (verifiedOnly && !verified) continue;
    return owner;
  }
  return null;
}

function setEmployeeEmail_(citizenID, email, verified) {
  const sheet = getSheet_(CONFIG.SHEETS.EMPLOYEES);
  const last = sheet.getLastRow();
  if (last <= 1) return false;
  // Chi doc cot C de tim dong, khong doc ca bang.
  const citizens = sheet.getRange(2, 3, last - 1, 1).getValues();
  let updated = false;
  citizens.forEach(function(row, i) {
    if (normalizeCitizenID_(row[0]) !== citizenID) return;
    sheet.getRange(i + 2, 13, 1, 3).setValues([[email, !!verified, nowString_()]]);
    updated = true;
  });
  return updated;
}

// Buoc 1: nhan vien nhap Gmail -> luu ngay (CHUA xac minh), KHONG gui mail.
function saveEmployeeEmail_(body) {
  ensureSystem_();
  if (!getSettings_().emailRequestEnabled) return { success: false, error: 'EMAIL_FEATURE_DISABLED' };
  const session = requireEmployeeSession_(body.token);
  if (!session) return { success: false, error: 'SESSION_EXPIRED' };
  const employee = findEmployeeByCitizenID_(session.citizenID);
  if (!employee || !employee.active) return { success: false, error: 'EMPLOYEE_NOT_FOUND' };
  if (employee.mustChangePassword) return { success: false, error: 'PASSWORD_CHANGE_REQUIRED' };
  if (employee.emailVerified) return { success: false, error: 'EMAIL_ALREADY_REGISTERED' };
  const email = normalizeEmail_(body.email);
  if (!validEmail_(email)) return { success: false, error: 'EMAIL_INVALID' };
  if (findEmailOwner_(email, employee.citizenID, true)) return { success: false, error: 'EMAIL_ALREADY_USED' };

  if (email !== employee.email) {
    // Chan viec ghi Sheet lien tuc (khong ton mail nhung van nen gioi han).
    const slot = reserveOtpSlot_('SAVE', employee.citizenID, CONFIG.EMAIL_SAVE_PER_DAY);
    if (!slot.ok) return { success: false, error: slot.busy ? 'SERVER_BUSY' : 'EMAIL_SAVE_LIMIT' };
    setEmployeeEmail_(employee.citizenID, email, false);
    CacheService.getScriptCache().remove(pendingKey_('EMAIL_REGISTER', employee.citizenID));
    writeAudit_(employee.citizenID, 'EMPLOYEE', 'EMAIL_SAVED_UNVERIFIED', employee.citizenID, '',
      'Gmail saved without OTP verification: ' + maskEmail_(email));
    employee.email = email;
  }
  return { success: true, emailState: emailClientState_(employee) };
}

// Buoc 2 (co the lam sau): gui OTP xac minh den Gmail da luu. Toi da 1 lan/ngay.
function requestEmailRegistrationOtp_(body) {
  ensureSystem_();
  if (!getSettings_().emailRequestEnabled) return { success: false, error: 'EMAIL_FEATURE_DISABLED' };
  const session = requireEmployeeSession_(body.token);
  if (!session) return { success: false, error: 'SESSION_EXPIRED' };
  const employee = findEmployeeByCitizenID_(session.citizenID);
  if (!employee || !employee.active) return { success: false, error: 'EMPLOYEE_NOT_FOUND' };
  if (employee.mustChangePassword) return { success: false, error: 'PASSWORD_CHANGE_REQUIRED' };
  if (employee.emailVerified) return { success: false, error: 'EMAIL_ALREADY_REGISTERED' };
  if (!employee.email || !validEmail_(employee.email)) return { success: false, error: 'EMAIL_NOT_SAVED' };
  if (findEmailOwner_(employee.email, employee.citizenID, true)) return { success: false, error: 'EMAIL_ALREADY_USED' };
  const result = sendEmailOtp_(employee, employee.email, 'EMAIL_REGISTER');
  result.emailState = emailClientState_(employee);
  return result;
}

function verifyEmailRegistrationOtp_(body) {
  ensureSystem_();
  const session = requireEmployeeSession_(body.token);
  if (!session) return { success: false, error: 'SESSION_EXPIRED' };
  const challengeId = resolveChallengeId_(body.challengeId, 'EMAIL_REGISTER', session.citizenID);
  const result = consumeEmailOtp_(challengeId, body.otp, 'EMAIL_REGISTER');
  if (result.error) return { success: false, error: result.error };
  const c = result.challenge;
  if (c.citizenID !== session.citizenID) return { success: false, error: 'OTP_INVALID' };
  const employee = findEmployeeByCitizenID_(c.citizenID);
  // Neu nhan vien da sua Gmail sau khi gui OTP thi ma cu khong con hop le.
  if (!employee || !employee.active || employee.email !== c.email) return { success: false, error: 'OTP_EXPIRED' };
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    if (findEmailOwner_(c.email, c.citizenID, true)) return { success: false, error: 'EMAIL_ALREADY_USED' };
    setEmployeeEmail_(c.citizenID, c.email, true);
  } finally { lock.releaseLock(); }
  employee.emailVerified = true;
  writeAudit_(c.citizenID, 'EMPLOYEE', 'EMAIL_REGISTERED', c.citizenID, '', 'Gmail ownership verified and saved');
  return { success: true, email: c.email, emailState: emailClientState_(employee) };
}

function requestEmailChangeOtp_(body) {
  ensureSystem_();
  if (!getSettings_().emailRequestEnabled) return { success: false, error: 'EMAIL_FEATURE_DISABLED' };
  const session = requireEmployeeSession_(body.token);
  if (!session) return { success: false, error: 'SESSION_EXPIRED' };
  const employee = findEmployeeByCitizenID_(session.citizenID);
  const email = normalizeEmail_(body.email);
  if (!employee || !employee.emailVerified) return { success: false, error: 'EMAIL_NOT_REGISTERED' };
  if (!validEmail_(email)) return { success: false, error: 'EMAIL_INVALID' };
  if (email === employee.email) return { success: false, error: 'EMAIL_SAME' };
  if (employee.emailUpdatedAt) {
    const lastChange = new Date(employee.emailUpdatedAt).getTime();
    if (lastChange && Date.now() - lastChange < 30 * 24 * 60 * 60 * 1000) return { success: false, error: 'EMAIL_CHANGE_COOLDOWN' };
  }
  if (findEmailOwner_(email, employee.citizenID, true)) return { success: false, error: 'EMAIL_ALREADY_USED' };
  const result = sendEmailOtp_(employee, employee.email, 'EMAIL_CHANGE');
  if (result.success) {
    CacheService.getScriptCache().put('email_change_target_' + result.challengeId, email, otpTtlSeconds_('EMAIL_CHANGE'));
  }
  result.emailState = emailClientState_(employee);
  return result;
}

function verifyEmailChangeOtp_(body) {
  ensureSystem_();
  const session = requireEmployeeSession_(body.token);
  if (!session) return { success: false, error: 'SESSION_EXPIRED' };
  const challengeId = resolveChallengeId_(body.challengeId, 'EMAIL_CHANGE', session.citizenID);
  const result = consumeEmailOtp_(challengeId, body.otp, 'EMAIL_CHANGE');
  if (result.error) return { success: false, error: result.error };
  const c = result.challenge;
  const cache = CacheService.getScriptCache();
  const target = normalizeEmail_(cache.get('email_change_target_' + challengeId));
  cache.remove('email_change_target_' + challengeId);
  if (c.citizenID !== session.citizenID || !target) return { success: false, error: 'OTP_EXPIRED' };
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    if (findEmailOwner_(target, c.citizenID, true)) return { success: false, error: 'EMAIL_ALREADY_USED' };
    setEmployeeEmail_(c.citizenID, target, true);
  } finally { lock.releaseLock(); }
  writeAudit_(c.citizenID, 'EMPLOYEE', 'EMAIL_CHANGED', c.citizenID, '', 'Email changed after verification of previous email');
  const employee = findEmployeeByCitizenID_(c.citizenID);
  return { success: true, email: target, emailState: employee ? emailClientState_(employee) : null };
}

function requestEmailPasswordResetOtp_(body) {
  ensureSystem_();
  const citizenID = normalizeCitizenID_(body.citizenID);
  if (!/^\d{12}$/.test(citizenID)) return { success: true, message: 'IF_MATCH_OTP_SENT' };
  const employee = findEmployeeByCitizenID_(citizenID);
  if (!employee || !employee.active || !employee.emailVerified || !validEmail_(employee.email)) {
    writeAudit_(citizenID, 'EMPLOYEE', 'PASSWORD_RESET_NO_EMAIL', citizenID, '', 'First recovery requires HR identity verification');
    return { success: false, error: 'HR_VERIFICATION_REQUIRED' };
  }
  const result = sendEmailOtp_(employee, employee.email, 'PASSWORD_RESET');
  if (result.success) result.maskedEmail = maskEmail_(employee.email);
  return result;
}

function verifyEmailPasswordResetOtp_(body) {
  ensureSystem_();
  const newPassword = String(body.newPassword || '');
  if (newPassword.length < 8 || newPassword !== String(body.confirmPassword || '')) return { success: false, error: newPassword.length < 8 ? 'PASSWORD_TOO_SHORT' : 'PASSWORD_CONFIRM_MISMATCH' };
  const result = consumeEmailOtp_(body.challengeId, body.otp, 'PASSWORD_RESET');
  if (result.error) return { success: false, error: result.error };
  const c = result.challenge;
  const employee = findEmployeeByCitizenID_(c.citizenID);
  if (!employee || !employee.active || !employee.emailVerified || employee.email !== c.email) return { success: false, error: 'OTP_EXPIRED' };
  const hash = createPasswordHash_(newPassword);
  updateEmployeePasswordRows_(c.citizenID, hash, false);
  revokeEmployeeSessions_(c.citizenID);
  writeAudit_(c.citizenID, 'EMPLOYEE', 'PASSWORD_RESET_EMAIL_OTP', c.citizenID, '', 'Password reset using verified Gmail OTP');
  return { success: true, message: 'PASSWORD_RESET' };
}

function adminApproveFirstRecovery_(body) {
  const session = requireAdminSession_(body.token);
  if (!session) return { success: false, error: 'UNAUTHORIZED' };
  const citizenID = normalizeCitizenID_(body.citizenID);
  const employee = findEmployeeByCitizenID_(citizenID);
  if (!employee || !employee.active) return { success: false, error: 'EMPLOYEE_NOT_FOUND' };
  const codeSeed = parseInt(Utilities.getUuid().replace(/-/g, '').slice(0, 12), 16) || 0;
  const code = String(10000000 + (codeSeed % 90000000));
  CacheService.getScriptCache().put('hr_first_recovery_' + digestKey_(citizenID), digestKey_(code), 1800);
  writeAudit_(session.username, 'ADMIN', 'HR_FIRST_RECOVERY_APPROVED', citizenID, '', 'HR identity verification completed; one-time code issued');
  return { success: true, recoveryCode: code, expiresIn: 1800 };
}

function verifyHrFirstRecovery_(body) {
  ensureSystem_();
  const citizenID = normalizeCitizenID_(body.citizenID);
  const key = 'hr_first_recovery_' + digestKey_(citizenID);
  const cache = CacheService.getScriptCache();
  const expected = cache.get(key);
  const attemptsKey = key + '_attempts';
  const attempts = Number(cache.get(attemptsKey) || 0);
  const supplied = digestKey_(String(body.recoveryCode || '').trim());
  if (!expected || attempts >= 5 || supplied !== expected) {
    if (expected && attempts < 5) cache.put(attemptsKey, String(attempts + 1), 1800);
    writeAudit_(citizenID, 'EMPLOYEE', 'HR_FIRST_RECOVERY_CODE_FAILED', citizenID, '', 'Invalid/expired HR recovery code');
    return { success: false, error: 'HR_RECOVERY_CODE_INVALID' };
  }
  const employee = findEmployeeByCitizenID_(citizenID);
  const newPassword = String(body.newPassword || '');
  if (!employee || !employee.active) return { success: false, error: 'EMPLOYEE_NOT_FOUND' };
  if (newPassword.length < 8 || newPassword !== String(body.confirmPassword || '')) return { success: false, error: newPassword.length < 8 ? 'PASSWORD_TOO_SHORT' : 'PASSWORD_CONFIRM_MISMATCH' };
  cache.remove(key);
  cache.remove(attemptsKey);
  const hash = createPasswordHash_(newPassword);
  updateEmployeePasswordRows_(citizenID, hash, false);
  revokeEmployeeSessions_(citizenID);
  writeAudit_(citizenID, 'EMPLOYEE', 'FIRST_PASSWORD_RECOVERY_HR', citizenID, '', 'First password recovery completed after HR identity verification');
  return { success: true, message: 'PASSWORD_RESET' };
}

function adminVerifyEmailChange_(body) {
  const session = requireAdminSession_(body.token);
  if (!session) return { success: false, error: 'UNAUTHORIZED' };
  const citizenID = normalizeCitizenID_(body.citizenID);
  const email = normalizeEmail_(body.email);
  const employee = findEmployeeByCitizenID_(citizenID);
  if (!employee || !employee.active) return { success: false, error: 'EMPLOYEE_NOT_FOUND' };
  if (!validEmail_(email) || findEmailOwner_(email, citizenID, true)) return { success: false, error: 'EMAIL_INVALID_OR_USED' };
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    if (findEmailOwner_(email, citizenID, true)) return { success: false, error: 'EMAIL_INVALID_OR_USED' };
    setEmployeeEmail_(citizenID, email, true);
  } finally { lock.releaseLock(); }
  writeAudit_(session.username, 'ADMIN', 'HR_EMAIL_CHANGE_VERIFIED', citizenID, '', 'HR verified identity and updated employee Gmail');
  return { success: true };
}

function adminEmailReport_(body) {
  const session = requireAdminSession_(body.token);
  if (!session) return { success: false, error: 'UNAUTHORIZED' };
  const employees = readEmployees_();
  const report = employees.map(function(e) { return { employeeCode:e.employeeCode, fullName:e.fullName, citizenID:e.citizenID, department:e.department, active:e.active, email:e.email, emailVerified:e.emailVerified }; });
  const summary = { total: report.length, verified: report.filter(function(e){return e.emailVerified;}).length, unregistered: report.filter(function(e){return !e.email;}).length, unverified: report.filter(function(e){return !!e.email && !e.emailVerified;}).length };
  writeAudit_(session.username, 'ADMIN', 'VIEW_EMAIL_REPORT', '', '', 'Admin viewed Gmail verification report');
  return { success: true, summary: summary, employees: report };
}

function normalizePhoneNumber_(value) {
  if (value === null || value === undefined || value === '') return '';

  let text = String(value).trim().replace(/^'/, '');
  // Remove Excel's trailing decimal suffix for numeric cells.
  text = text.replace(/\.0+$/, '');
  // Keep digits only: handles spaces, dots, hyphens and parentheses.
  text = text.replace(/\D/g, '');

  // Excel stores a numeric phone as 9 digits when the leading zero was lost.
  if (text.length === 9) text = '0' + text;

  return /^0\d{9}$/.test(text) ? text : '';
}

function requestPasswordResetOtp_(body) {
  ensureSystem_();

  const citizenID = normalizeCitizenID_(body.citizenID);
  const submittedPhone = normalizePhoneNumber_(body.phoneNumber);
  if (!/^\d{12}$/.test(citizenID) || !submittedPhone) {
    return { success: true, message: 'IF_MATCH_OTP_SENT' };
  }

  const employee = findEmployeeByCitizenID_(citizenID);
  if (!employee || !employee.active || !employee.phoneNumber ||
      employee.phoneNumber !== submittedPhone) {
    writeAudit_(citizenID, 'EMPLOYEE', 'PASSWORD_RESET_OTP_REJECTED',
      citizenID, '', 'Employee inactive, CitizenID not found or phone mismatch');
    return { success: true, message: 'IF_MATCH_OTP_SENT' };
  }

  const cache = CacheService.getScriptCache();
  const throttleKey = 'pwd_otp_' + digestKey_(citizenID);
  const dailyKey = 'pwd_otp_daily_' + digestKey_(citizenID);
  if (cache.get(throttleKey)) return { success: false, error: 'OTP_RATE_LIMITED' };
  const dailyCount = Number(cache.get(dailyKey) || 0);
  if (dailyCount >= 5) return { success: false, error: 'OTP_DAILY_LIMIT' };

  const apiKey = PropertiesService.getScriptProperties().getProperty('EASYOTP_API_KEY');
  const apiSecret = PropertiesService.getScriptProperties().getProperty('EASYOTP_API_SECRET');
  if (!apiKey || !apiSecret) return { success: false, error: 'OTP_PROVIDER_NOT_CONFIGURED' };

  const response = UrlFetchApp.fetch('https://eotp.com.vn/api/v1/otp/send', {
    method: 'post', contentType: 'application/json',
    headers: { 'X-Api-Key': apiKey, 'X-Api-Secret': apiSecret },
    payload: JSON.stringify({ phone: submittedPhone, country_code: '84', channel: 'sms' }),
    muteHttpExceptions: true
  });
  let result = {};
  try { result = JSON.parse(response.getContentText() || '{}'); }
  catch (error) { throw new Error('OTP_PROVIDER_INVALID_RESPONSE'); }
  if (response.getResponseCode() < 200 || response.getResponseCode() >= 300 ||
      result.ok !== true || !result.request_id) {
    console.error('eOTP send failed: ' + String(result.error || response.getResponseCode()));
    return { success: false, error: 'OTP_SEND_FAILED' };
  }

  const challengeId = Utilities.getUuid().replace(/-/g, '');
  cache.put('pwd_challenge_' + challengeId, JSON.stringify({
    citizenID: employee.citizenID, requestId: String(result.request_id), phoneNumber: submittedPhone
  }), 300);
  cache.put(throttleKey, '1', 60);
  cache.put(dailyKey, String(dailyCount + 1), 21600);
  writeAudit_(employee.citizenID, 'EMPLOYEE', 'PASSWORD_RESET_OTP_SENT',
    employee.citizenID, '', 'Password reset OTP requested');
  return { success: true, message: 'IF_MATCH_OTP_SENT', challengeId: challengeId,
    expiresIn: 300, resendAfter: 60 };
}

function verifyPasswordResetOtp_(body) {
  ensureSystem_();

  const challengeId = String(body.challengeId || '').trim();
  const code = String(body.otp || '').trim();
  const newPassword = String(body.newPassword || '');
  const confirmPassword = String(body.confirmPassword || '');

  if (!challengeId || !code || !newPassword || !confirmPassword) {
    return { success: false, error: 'PASSWORD_REQUIRED' };
  }
  if (newPassword !== confirmPassword) {
    return { success: false, error: 'PASSWORD_CONFIRM_MISMATCH' };
  }
  if (newPassword.length < 8) {
    return { success: false, error: 'PASSWORD_TOO_SHORT' };
  }

  const cache = CacheService.getScriptCache();
  const cacheKey = 'pwd_challenge_' + challengeId;
  const raw = cache.get(cacheKey);
  if (!raw) {
    return { success: false, error: 'OTP_EXPIRED' };
  }

  const challenge = JSON.parse(raw);
  const employee = findEmployeeByCitizenID_(challenge.citizenID);
  if (!employee || !employee.active ||
      employee.phoneNumber !== challenge.phoneNumber) {
    cache.remove(cacheKey);
    return { success: false, error: 'OTP_EXPIRED' };
  }

  const apiKey = PropertiesService.getScriptProperties().getProperty('EASYOTP_API_KEY');
  const apiSecret = PropertiesService.getScriptProperties().getProperty('EASYOTP_API_SECRET');
  if (!apiKey || !apiSecret) {
    return { success: false, error: 'OTP_PROVIDER_NOT_CONFIGURED' };
  }

  const response = UrlFetchApp.fetch('https://eotp.com.vn/api/v1/otp/verify', {
    method: 'post',
    contentType: 'application/json',
    headers: {
      'X-Api-Key': apiKey,
      'X-Api-Secret': apiSecret
    },
    payload: JSON.stringify({
      request_id: challenge.requestId,
      code: code,
      phone: challenge.phoneNumber,
      country_code: '84'
    }),
    muteHttpExceptions: true
  });

  let result = {};
  try {
    result = JSON.parse(response.getContentText() || '{}');
  } catch (error) {
    throw new Error('OTP_PROVIDER_INVALID_RESPONSE');
  }

  if (response.getResponseCode() < 200 || response.getResponseCode() >= 300 ||
      result.ok !== true || result.verified !== true) {
    const providerError = String(result.error || '');
    if (providerError === 'expired' || providerError === 'too_many_attempts' ||
        providerError === 'not_found') {
      cache.remove(cacheKey);
    }
    return {
      success: false,
      error: providerError === 'expired' ? 'OTP_EXPIRED' :
        providerError === 'too_many_attempts' ? 'OTP_TOO_MANY_ATTEMPTS' : 'OTP_INVALID'
    };
  }

  const passwordData = createPasswordHash_(newPassword);
  updateEmployeePasswordRows_(employee.citizenID, passwordData, false);

  // Revoke every active employee session after password recovery.
  revokeEmployeeSessions_(employee.citizenID);
  cache.remove(cacheKey);

  writeAudit_(employee.citizenID, 'EMPLOYEE', 'SELF_SERVICE_PASSWORD_RESET',
    employee.citizenID, '', 'Password reset by verified SMS OTP');

  return { success: true, message: 'PASSWORD_RESET' };
}

function updateEmployeePasswordRows_(citizenID, passwordData, mustChange) {
  const sheet = getSheet_(CONFIG.SHEETS.EMPLOYEES);
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return;
  const values = sheet.getRange(2, 1, lastRow - 1, EMPLOYEE_HEADERS.length).getValues();
  const now = nowString_();
  for (let i = 0; i < values.length; i++) {
    if (normalizeCitizenID_(values[i][2]) !== normalizeCitizenID_(citizenID)) continue;
    sheet.getRange(i + 2, 7, 1, 4).setValues([[passwordData.hash, passwordData.salt, !!mustChange, values[i][9]]]);
    sheet.getRange(i + 2, 11).setValue(now);
  }
}

function revokeEmployeeSessions_(citizenID) {
  const sheet = getSheet_(CONFIG.SHEETS.SESSIONS);
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return;

  const target = normalizeCitizenID_(citizenID);

  // Tap ma nhan vien (hien tai + lich su) cua CitizenID nay, doc 1 lan duy nhat,
  // thay vi tra cuu lai ca sheet cho tung dong session.
  const codeSet = {};
  const empSheet = getSheet_(CONFIG.SHEETS.EMPLOYEES);
  const empLast = empSheet.getLastRow();
  if (empLast > 1) {
    empSheet.getRange(2, 1, empLast - 1, 3).getValues().forEach(function(r) {
      if (normalizeCitizenID_(r[2]) === target && r[0]) {
        codeSet[String(r[0]).trim().toUpperCase()] = true;
      }
    });
  }
  getEmployeeCodeAliases_(target).forEach(function(code) { codeSet[code] = true; });

  // Chi doc cot D (employeeKey) den G (active) cua Sessions.
  const n = lastRow - 1;
  const values = sheet.getRange(2, 4, n, 4).getValues();
  const now = Date.now();
  let changed = false;
  const activeCol = values.map(function(row) {
    const isActive = row[3] === true || String(row[3]).toLowerCase() === 'true';
    if (!isActive) return [row[3]];
    const key = String(row[0] || '').trim();
    const normalized = normalizeCitizenID_(key);
    const matches = /^\d{12}$/.test(normalized)
      ? normalized === target
      : !!codeSet[key.toUpperCase()];
    if (matches) { changed = true; return [false]; }
    return [row[3]];
  });
  if (changed) sheet.getRange(2, 7, n, 1).setValues(activeCol);
}

/**
 * Don dep session het han de sheet Sessions khong phinh to (lam cham moi thao tac).
 * Chay thu cong 1 lan, sau do dat Trigger (Time-driven > Day timer) cho ham nay.
 */
function cleanupExpiredSessions() {
  const sheet = getSheet_(CONFIG.SHEETS.SESSIONS);
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return { removed: 0 };
  const values = sheet.getRange(2, 1, lastRow - 1, SESSION_HEADERS.length).getValues();
  const cutoff = Date.now() - 24 * 3600 * 1000;
  const keep = values.filter(function(row) {
    const exp = new Date(row[5]).getTime();
    return !isNaN(exp) && exp > cutoff;
  });
  const removed = values.length - keep.length;
  if (removed > 0) {
    sheet.getRange(2, 1, values.length, SESSION_HEADERS.length).clearContent();
    if (keep.length) sheet.getRange(2, 1, keep.length, SESSION_HEADERS.length).setValues(keep);
  }
  console.log('cleanupExpiredSessions removed=' + removed + ' kept=' + keep.length);
  return { removed: removed, kept: keep.length };
}

function digestKey_(value) {
  const bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    String(value),
    Utilities.Charset.UTF_8
  );
  return Utilities.base64EncodeWebSafe(bytes).replace(/=+$/g, '');
}

function changePassword_(body) {
  ensureSystem_();
  const session = requireEmployeeSession_(body.token);

  if (!session) {
    return {
      success: false,
      error: 'SESSION_EXPIRED'
    };
  }

  const currentPassword = String(
    body.currentPassword || ''
  );

  const newPassword = String(
    body.newPassword || ''
  );

  const confirmPassword = String(
    body.confirmPassword || ''
  );

  if (!currentPassword || !newPassword || !confirmPassword) {
    return {
      success: false,
      error: 'PASSWORD_REQUIRED'
    };
  }

  if (newPassword !== confirmPassword) {
    return {
      success: false,
      error: 'PASSWORD_CONFIRM_MISMATCH'
    };
  }

  if (newPassword.length < 8) {
    return {
      success: false,
      error: 'PASSWORD_TOO_SHORT'
    };
  }

  if (currentPassword === newPassword) {
    return {
      success: false,
      error: 'PASSWORD_MUST_BE_DIFFERENT'
    };
  }

  const employee = findEmployeeByCitizenID_(
    session.citizenID
  );

  if (!employee) {
    return {
      success: false,
      error: 'EMPLOYEE_NOT_FOUND'
    };
  }

  if (
    !verifyPassword_(
      currentPassword,
      employee.passwordHash,
      employee.passwordSalt
    )
  ) {
    return {
      success: false,
      error: 'CURRENT_PASSWORD_INVALID'
    };
  }

  const passwordData = createPasswordHash_(newPassword);

  const sheet = getSheet_(CONFIG.SHEETS.EMPLOYEES);

  updateEmployeePasswordRows_(employee.citizenID, passwordData, false);

  writeAudit_(
    employee.employeeCode,
    'EMPLOYEE',
    'CHANGE_PASSWORD',
    employee.employeeCode,
    '',
    'Employee changed password'
  );

  return {
    success: true,
    message: 'PASSWORD_CHANGED'
  };
}

function getPayroll_(body) {
  ensureSystem_();
  const session = requireEmployeeSession_(body.token);

  if (!session) {
    return {
      success: false,
      error: 'SESSION_EXPIRED'
    };
  }

  const employee = findEmployeeByCitizenID_(
    session.citizenID
  );

  if (!employee) {
    return {
      success: false,
      error: 'EMPLOYEE_NOT_FOUND'
    };
  }

  if (employee.mustChangePassword) {
    return {
      success: false,
      error: 'PASSWORD_CHANGE_REQUIRED'
    };
  }

  const settings = getSettings_();

  // Server tu quyet dinh (khong tin co skipEmail do client gui len).
  if (settings.emailRequestEnabled && !settings.emailAllowSkip && !employee.email) {
    return {
      success: false,
      error: 'EMAIL_REGISTRATION_REQUIRED'
    };
  }

  const payrolls = getPayrollHistoryForEmployee_(
    employee.citizenID, employee.employeeCode
  );

  return {
    success: true,
    payrolls: payrolls,
    payroll: payrolls.length ? payrolls[0] : null,
    emailState: emailClientState_(employee, settings)
  };
}

function logout_(body) {
  const token = String(body.token || '');

  if (!token) {
    return {
      success: true
    };
  }

  const sheet = getSheet_(CONFIG.SHEETS.SESSIONS);
  const values = sheet.getDataRange().getValues();

  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === token) {
      sheet.getRange(i + 1, 7).setValue(false);
      break;
    }
  }

  return {
    success: true
  };
}

function adminLogin_(body) {
  ensureSystem_();

  const username = String(body.username || '').trim();
  const password = String(body.password || '');

  const admin = findAdmin_(username);

  if (!admin || !admin.active) {
    writeAudit_(
      username,
      'ADMIN',
      'ADMIN_LOGIN_FAILED',
      username,
      '',
      'Admin not found'
    );

    return {
      success: false,
      error: 'INVALID_LOGIN'
    };
  }

  if (
    !verifyPassword_(
      password,
      admin.passwordHash,
      admin.passwordSalt
    )
  ) {
    writeAudit_(
      username,
      'ADMIN',
      'ADMIN_LOGIN_FAILED',
      username,
      '',
      'Invalid password'
    );

    return {
      success: false,
      error: 'INVALID_LOGIN'
    };
  }

  const token = createSession_(
    username,
    'ADMIN'
  );

  writeAudit_(
    username,
    'ADMIN',
    'ADMIN_LOGIN',
    username,
    '',
    'Admin login'
  );

  return {
    success: true,
    token: token,
    role: 'ADMIN',
    username: username
  };
}

function adminEmployees_(body) {
  const session = requireAdminSession_(body.token);

  if (!session) {
    return {
      success: false,
      error: 'UNAUTHORIZED'
    };
  }

  const employees = readEmployees_();

  writeAudit_(
    session.username,
    'ADMIN',
    'VIEW_EMPLOYEES',
    '',
    '',
    'Admin viewed employee list'
  );

  return {
    success: true,
    employees: employees
  };
}

function adminSearchEmployees_(body) {
  const session = requireAdminSession_(body.token);

  if (!session) {
    return {
      success: false,
      error: 'UNAUTHORIZED'
    };
  }

  const keyword = String(
    body.keyword || ''
  ).trim().toLowerCase();

  const employees = readEmployees_();

  const filtered = employees.filter(function(employee) {
    return (
      String(employee.employeeCode).toLowerCase().includes(keyword) ||
      String(employee.fullName).toLowerCase().includes(keyword) ||
      String(employee.citizenID).toLowerCase().includes(keyword) ||
      String(employee.department).toLowerCase().includes(keyword) ||
      String(employee.section).toLowerCase().includes(keyword)
    );
  });

  return {
    success: true,
    employees: filtered
  };
}

function adminResetPassword_(body) {
  const session = requireAdminSession_(body.token);

  if (!session) {
    return {
      success: false,
      error: 'UNAUTHORIZED'
    };
  }

  const employeeCode = String(
    body.employeeCode || ''
  ).trim();

  if (!employeeCode) {
    return {
      success: false,
      error: 'EMPLOYEE_CODE_REQUIRED'
    };
  }

  const employee = findEmployeeByEmployeeCode_(
    employeeCode
  );

  if (!employee) {
    return {
      success: false,
      error: 'EMPLOYEE_NOT_FOUND'
    };
  }

  const defaultPassword = employee.employeeCode;

  const passwordData = createPasswordHash_(
    defaultPassword
  );

  const sheet = getSheet_(CONFIG.SHEETS.EMPLOYEES);

  sheet
    .getRange(employee.row, 7, 1, 4)
    .setValues([[
      passwordData.hash,
      passwordData.salt,
      true,
      true
    ]]);

  sheet
    .getRange(employee.row, 11)
    .setValue(nowString_());

  writeAudit_(
    session.username,
    'ADMIN',
    'RESET_PASSWORD',
    employeeCode,
    '',
    'Password reset to employee code'
  );

  return {
    success: true,
    message: 'PASSWORD_RESET',
    employeeCode: employeeCode
  };
}

function adminAuditLogs_(body) {
  const session = requireAdminSession_(body.token);

  if (!session) {
    return {
      success: false,
      error: 'UNAUTHORIZED'
    };
  }

  const sheet = getSheet_(CONFIG.SHEETS.AUDIT);

  const lastRow = sheet.getLastRow();

  if (lastRow <= 1) {
    return {
      success: true,
      logs: []
    };
  }

  const startRow = Math.max(
    2,
    lastRow - 499
  );

  const numberOfRows =
    lastRow - startRow + 1;

  const values = sheet
    .getRange(
      startRow,
      1,
      numberOfRows,
      AUDIT_HEADERS.length
    )
    .getValues();

  const logs = values.reverse().map(function(row) {
    return {
      timestamp: row[0],
      username: row[1],
      role: row[2],
      action: row[3],
      target: row[4],
      ip: row[5],
      details: row[6]
    };
  });

  return {
    success: true,
    logs: logs
  };
}

function adminSyncStatus_(body) {
  const session = requireAdminSession_(body.token);

  if (!session) {
    return {
      success: false,
      error: 'UNAUTHORIZED'
    };
  }

  const sheet = getSheet_(CONFIG.SHEETS.SYNC);

  const lastRow = sheet.getLastRow();

  if (lastRow <= 1) {
    return {
      success: true,
      status: null
    };
  }

  const row = sheet
    .getRange(
      lastRow,
      1,
      1,
      SYNC_HEADERS.length
    )
    .getValues()[0];

  return {
    success: true,
    status: {
      timestamp: row[0],
      status: row[1],
      month: normalizeSalaryMonth_(row[2]),
      snackFile: row[3],
      flexibleFile: row[4],
      employeeCount: row[5],
      payrollCount: row[6],
      message: row[7]
    }
  };
}

function syncPayroll_(body) {
  if (
    String(body.apiKey || '') !==
    CONFIG.SYNC_API_KEY
  ) {
    return {
      success: false,
      error: 'INVALID_SYNC_KEY'
    };
  }

  ensureSystem_();

  const month = normalizeSalaryMonth_(body.salaryMonth);

  const records = Array.isArray(body.records)
    ? body.records
    : [];

  const source = body.source || {};

  if (!month) {
    return {
      success: false,
      error: 'SALARY_MONTH_REQUIRED'
    };
  }

  if (records.length === 0) {
    return {
      success: false,
      error: 'NO_RECORDS'
    };
  }

  const lock = LockService.getScriptLock();

  lock.waitLock(30000);

  try {
    const employeeSheet =
      getSheet_(CONFIG.SHEETS.EMPLOYEES);

    const payrollSheet =
      getSheet_(CONFIG.SHEETS.PAYROLL);

    const existingEmployees =
      readEmployeeIndex_();

    const payrollRows = [];

    // CitizenID is the stable identity. Deduplicate incoming rows by CitizenID;
    // use EmployeeCode only for legacy source rows without a valid CitizenID.
    const uniqueRecords = {};
    records.forEach(function(record) {
      const code = String(record.employeeCode || '').trim();
      const citizen = normalizeCitizenID_(record.citizenID);
      const uniqueKey = citizen ? 'CID:' + citizen : (code ? 'CODE:' + code.toUpperCase() : '');
      if (uniqueKey) uniqueRecords[uniqueKey] = record;
    });

    let employeeCount = 0;

    Object.keys(uniqueRecords).forEach(function(codeKey) {
      const record = uniqueRecords[codeKey];
      const employeeCode =
        String(record.employeeCode || '').trim();

      const fullName =
        String(record.fullName || '').trim();

      const citizenID =
        normalizeCitizenID_(record.citizenID);

      if (!employeeCode || !fullName) {
        return;
      }

      const employeeData = {
        employeeCode: employeeCode,
        fullName: fullName,
        citizenID: citizenID,
        department: String(record.department || ''),
        section: String(record.section || ''),
        position: String(record.position || ''),
        phoneNumber: normalizePhoneNumber_(record.phoneNumber)
      };

      upsertEmployee_(
        employeeSheet,
        existingEmployees,
        employeeData
      );

      employeeCount++;

      payrollRows.push(
        payrollRecordToRow_(
          record,
          month,
          employeeData
        )
      );
    });

    const replacedCount = deletePayrollMonth_(month);

    if (payrollRows.length > 0) {
      const startRow = payrollSheet.getLastRow() + 1;
      // Keep SalaryMonth as text so Google Sheets cannot turn 08-2026 into a Date.
      payrollSheet.getRange(2, 7, Math.max(1, payrollSheet.getMaxRows() - 1), 1).setNumberFormat('@');
      payrollSheet
        .getRange(startRow, 1, payrollRows.length, PAYROLL_HEADERS.length)
        .setValues(payrollRows);
    }

    const statusSheet =
      getSheet_(CONFIG.SHEETS.SYNC);

    const statusRow = statusSheet.getLastRow() + 1;
    statusSheet.getRange(statusRow, 3).setNumberFormat('@');
    statusSheet.getRange(statusRow, 1, 1, SYNC_HEADERS.length).setValues([[
      nowString_(),
      'SUCCESS',
      month,
      source.snackFile || '',
      source.flexibleFile || '',
      employeeCount,
      payrollRows.length,
      'Payroll synchronized successfully'
    ]]);

    writeAudit_(
      'VBA_SYNC',
      'SYSTEM',
      'SYNC_PAYROLL',
      month,
      '',
      'Payroll synchronization completed'
    );

    return {
      success: true,
      month: month,
      employeeCount: employeeCount,
      payrollCount: payrollRows.length,
      replacedCount: replacedCount
    };
  } catch (error) {
    const statusSheet =
      getSheet_(CONFIG.SHEETS.SYNC);

    const errorRow = statusSheet.getLastRow() + 1;
    statusSheet.getRange(errorRow, 3).setNumberFormat('@');
    statusSheet.getRange(errorRow, 1, 1, SYNC_HEADERS.length).setValues([[
      nowString_(),
      'ERROR',
      month,
      source.snackFile || '',
      source.flexibleFile || '',
      0,
      0,
      String(error.message || error)
    ]]);

    throw error;
  } finally {
    lock.releaseLock();
  }
}

function payrollRecordToRow_(
  record,
  month,
  employee
) {
  // Excel khong co cot OtherIncome rieng. Muc III la tong cac subgroup.
  const otherIncome =
    numberValue_(record.otherMoney) +
    numberValue_(record.disciplinaryMoney) +
    numberValue_(record.loyalty2Years) +
    numberValue_(record.loyalty5Years) +
    numberValue_(record.loyalty10Years) +
    numberValue_(record.housingAllowance) +
    numberValue_(record.transportationAllowance) +
    numberValue_(record.attendanceBonus) +
    numberValue_(record.commissionAndOverTargetBonus) +
    numberValue_(record.severanceAndUnusedLeave);

  return [
    employee.employeeCode,
    employee.fullName,
    employee.citizenID,
    employee.department,
    employee.section,
    employee.position,
    month,

    numberValue_(record.basicSalary),
    numberValue_(record.workingDays),
    numberValue_(record.holidayDays),
    numberValue_(record.paidLeaveDays),
    numberValue_(record.unpaidLeaveDays),

    numberValue_(record.overtimeHours),
    numberValue_(record.holidayWorkHours),
    numberValue_(record.holidayOvertimeHours),

    numberValue_(record.minimumRegionalLeaveDays),
    numberValue_(record.nightHolidayOvertimeHours),
    numberValue_(record.nightOvertimeHours),

    numberValue_(record.holidayWorkDayHours),
    numberValue_(record.holidayOvertimeDayHours),
    numberValue_(record.nightShiftDays),

    numberValue_(record.otherMoney),
    numberValue_(record.disciplinaryMoney),
    numberValue_(record.loyalty2Years),
    numberValue_(record.loyalty5Years),
    numberValue_(record.loyalty10Years),
    numberValue_(record.housingAllowance),
    numberValue_(record.transportationAllowance),
    numberValue_(record.attendanceBonus),
    numberValue_(record.severanceAndUnusedLeave),

    numberValue_(record.monthlySalary),
    numberValue_(record.overtimeSalary),
    numberValue_(record.commissionAndOverTargetBonus),
    otherIncome,

    numberValue_(record.otherDeductions),
    numberValue_(record.advancePayment),

    numberValue_(record.socialInsurance),
    numberValue_(record.healthInsurance),
    numberValue_(record.unemploymentInsurance),
    numberValue_(record.personalIncomeTax),

    numberValue_(record.grossIncome),
    numberValue_(record.netSalary),
    numberValue_(record.nightHolidayOvertimeDayHours),

    nowString_()
  ];
}

function deletePayrollMonth_(month) {
  const sheet = getSheet_(CONFIG.SHEETS.PAYROLL);
  const targetMonth = normalizeSalaryMonth_(month);
  const lastRow = sheet.getLastRow();

  if (lastRow <= 1 || !targetMonth) {
    return 0;
  }

  const rowCount = lastRow - 1;
  const values = sheet.getRange(2, 1, rowCount, PAYROLL_HEADERS.length).getValues();
  const kept = [];
  let removed = 0;

  values.forEach(function(row) {
    if (normalizeSalaryMonth_(row[6]) === targetMonth) {
      removed++;
    } else {
      kept.push(row);
    }
  });

  // Do not use deleteRow(). It can fail when the sheet has frozen rows.
  // Clear the data area and rewrite only the rows that must remain.
  sheet.getRange(2, 1, rowCount, PAYROLL_HEADERS.length).clearContent();

  if (kept.length > 0) {
    sheet.getRange(2, 1, kept.length, PAYROLL_HEADERS.length).setValues(kept);
  }

  return removed;
}

function upsertEmployee_(sheet, index, employee) {
  const citizenKey = normalizeCitizenID_(employee.citizenID);
  const codeKey = String(employee.employeeCode || '').trim().toUpperCase();
  let existing = citizenKey ? index.byCitizenID[citizenKey] : null;
  if (!existing && codeKey) existing = index.byCode[codeKey];

  if (!existing) {
    const passwordData = createPasswordHash_(employee.employeeCode);
    const newRow = [employee.employeeCode, employee.fullName, employee.citizenID,
      employee.department, employee.section, employee.position,
      passwordData.hash, passwordData.salt, true, true, nowString_(), employee.phoneNumber || ''];
    sheet.appendRow(newRow);
    const rowNumber = sheet.getLastRow();
    sheet.getRange(rowNumber, 3).setNumberFormat('@');
    sheet.getRange(rowNumber, 12).setNumberFormat('@');
    const entry = { row: rowNumber };
    if (citizenKey) index.byCitizenID[citizenKey] = entry;
    if (codeKey) index.byCode[codeKey] = entry;
    return;
  }

  // CitizenID is the stable account key. Changing EmployeeCode updates the
  // existing employee row and deliberately preserves password/status fields.
  const previousCode = String(sheet.getRange(existing.row, 1).getValue() || '').trim();
  const previousCodeKey = previousCode.toUpperCase();
  if (previousCode && previousCodeKey !== codeKey && citizenKey) {
    saveEmployeeCodeHistory_(citizenKey, previousCode);
  }
  sheet.getRange(existing.row, 1, 1, 6).setValues([[
    employee.employeeCode, employee.fullName, employee.citizenID,
    employee.department, employee.section, employee.position
  ]]);
  sheet.getRange(existing.row, 3).setNumberFormat('@');
  sheet.getRange(existing.row, 11).setValue(nowString_());
  if (employee.phoneNumber) {
    sheet.getRange(existing.row, 12).setNumberFormat('@');
    sheet.getRange(existing.row, 12).setValue(employee.phoneNumber);
  }
  if (previousCodeKey && previousCodeKey !== codeKey) delete index.byCode[previousCodeKey];
  if (codeKey) index.byCode[codeKey] = existing;
  if (citizenKey) index.byCitizenID[citizenKey] = existing;
}

function saveEmployeeCodeHistory_(citizenID, employeeCode) {
  const sheet = getSheet_(CONFIG.SHEETS.EMPLOYEE_CODE_HISTORY);
  const lastRow = sheet.getLastRow();
  const citizenKey = normalizeCitizenID_(citizenID);
  const codeKey = String(employeeCode || '').trim().toUpperCase();
  if (!citizenKey || !codeKey) return;
  if (lastRow > 1) {
    const values = sheet.getRange(2, 1, lastRow - 1, 2).getDisplayValues();
    const exists = values.some(function(row) {
      return normalizeCitizenID_(row[0]) === citizenKey &&
        String(row[1] || '').trim().toUpperCase() === codeKey;
    });
    if (exists) return;
  }
  const row = sheet.getLastRow() + 1;
  sheet.getRange(row, 1, 1, 3).setValues([[citizenKey, String(employeeCode).trim(), nowString_()]]);
  sheet.getRange(row, 1).setNumberFormat('@');
}

function getEmployeeCodeAliases_(citizenID) {
  const sheet = getSheet_(CONFIG.SHEETS.EMPLOYEE_CODE_HISTORY);
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  const citizenKey = normalizeCitizenID_(citizenID);
  const values = sheet.getRange(2, 1, lastRow - 1, 2).getDisplayValues();
  const result = [];
  values.forEach(function(row) {
    if (normalizeCitizenID_(row[0]) === citizenKey && row[1]) {
      result.push(String(row[1]).trim().toUpperCase());
    }
  });
  return result;
}

function readEmployeeIndex_() {
  const sheet = getSheet_(CONFIG.SHEETS.EMPLOYEES);
  const lastRow = sheet.getLastRow();
  const result = { byCode: {}, byCitizenID: {} };
  if (lastRow <= 1) return result;
  const values = sheet.getRange(2, 1, lastRow - 1, EMPLOYEE_HEADERS.length).getValues();
  values.forEach(function(row, index) {
    const employeeCode = String(row[0] || '').trim();
    const citizenID = normalizeCitizenID_(row[2]);
    const entry = { row: index + 2 };
    if (employeeCode) result.byCode[employeeCode.toUpperCase()] = entry;
    if (citizenID) {
      const current = result.byCitizenID[citizenID];
      const mustChange = row[8] === true || String(row[8]).toLowerCase() === 'true';
      const active = row[9] === true || String(row[9]).toLowerCase() === 'true';
      const currentPriority = current ? ((current.active ? 100 : 0) + (!current.mustChange ? 10 : 0)) : -1;
      const priority = (active ? 100 : 0) + (!mustChange ? 10 : 0);
      if (!current || priority > currentPriority) {
        entry.mustChange = mustChange;
        entry.active = active;
        result.byCitizenID[citizenID] = entry;
      }
    }
  });
  return result;
}

function findEmployeeByCitizenID_(citizenID) {
  const sheet = getSheet_(CONFIG.SHEETS.EMPLOYEES);
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return null;
  const target = normalizeCitizenID_(citizenID);
  const values = sheet.getRange(2, 1, lastRow - 1, EMPLOYEE_HEADERS.length).getValues();
  let best = null;
  let bestScore = -1;
  for (let i = 0; i < values.length; i++) {
    if (normalizeCitizenID_(values[i][2]) !== target) continue;
    const mustChange = values[i][8] === true || String(values[i][8]).toLowerCase() === 'true';
    const active = values[i][9] === true || String(values[i][9]).toLowerCase() === 'true';
    // Prefer an established password over a duplicate default account created
    // by an older EmployeeCode-based sync. Then prefer active/latest records.
    const updated = new Date(values[i][10] || 0).getTime() || 0;
    const score = (active ? 1000000000000000 : 0) + (!mustChange ? 1000000000000 : 0) + updated;
    if (score > bestScore) {
      bestScore = score;
      best = employeeFromRow_(values[i], i + 2);
    }
  }
  return best;
}

function findEmployeeByEmployeeCode_(code) {
  const sheet =
    getSheet_(CONFIG.SHEETS.EMPLOYEES);

  const lastRow = sheet.getLastRow();

  if (lastRow <= 1) {
    return null;
  }

  const values = sheet
    .getRange(
      2,
      1,
      lastRow - 1,
      EMPLOYEE_HEADERS.length
    )
    .getValues();

  for (let i = 0; i < values.length; i++) {
    if (
      String(values[i][0]).trim() ===
      String(code).trim()
    ) {
      return employeeFromRow_(
        values[i],
        i + 2
      );
    }
  }

  return null;
}

function employeeFromRow_(row, rowNumber) {
  return {
    row: rowNumber,
    employeeCode: String(row[0] || ''),
    fullName: String(row[1] || ''),
    citizenID: normalizeCitizenID_(row[2]),
    department: String(row[3] || ''),
    section: String(row[4] || ''),
    position: String(row[5] || ''),
    passwordHash: String(row[6] || ''),
    passwordSalt: String(row[7] || ''),
    mustChangePassword:
      row[8] === true ||
      String(row[8]).toLowerCase() === 'true',
    active:
      row[9] === true ||
      String(row[9]).toLowerCase() === 'true',
    updatedAt: String(row[10] || ''),
    phoneNumber: normalizePhoneNumber_(row[11]),
    email: normalizeEmail_(row[12]),
    emailVerified: row[13] === true || String(row[13]).toLowerCase() === 'true',
    emailUpdatedAt: String(row[14] || '')
  };
}

function readEmployees_() {
  const sheet =
    getSheet_(CONFIG.SHEETS.EMPLOYEES);

  const lastRow = sheet.getLastRow();

  if (lastRow <= 1) {
    return [];
  }

  const values = sheet
    .getRange(
      2,
      1,
      lastRow - 1,
      EMPLOYEE_HEADERS.length
    )
    .getValues();

  return values.map(function(row) {
    return {
      employeeCode: String(row[0] || ''),
      fullName: String(row[1] || ''),
      citizenID: normalizeCitizenID_(row[2]),
      department: String(row[3] || ''),
      section: String(row[4] || ''),
      position: String(row[5] || ''),
      mustChangePassword:
        row[8] === true ||
        String(row[8]).toLowerCase() === 'true',
      active:
        row[9] === true ||
        String(row[9]).toLowerCase() === 'true',
      updatedAt: String(row[10] || ''),
      email: normalizeEmail_(row[12]),
      emailVerified: row[13] === true || String(row[13]).toLowerCase() === 'true',
      emailUpdatedAt: String(row[14] || '')
    };
  });
}

function getPayrollHistoryForEmployee_(citizenID, currentEmployeeCode) {
  const sheet = getSheet_(CONFIG.SHEETS.PAYROLL);
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  const keyCitizen = normalizeCitizenID_(citizenID);
  const keyCode = String(currentEmployeeCode || '').trim().toUpperCase();
  const aliasCodes = getEmployeeCodeAliases_(keyCitizen);
  if (keyCode) aliasCodes.push(keyCode);
  const aliasSet = {};
  aliasCodes.forEach(function(code) { aliasSet[code] = true; });
  const values = sheet.getRange(2, 1, lastRow - 1, PAYROLL_HEADERS.length).getValues();
  const byMonth = {};
  for (let i = 0; i < values.length; i++) {
    const rowCitizen = normalizeCitizenID_(values[i][2]);
    const rowCode = String(values[i][0] || '').trim().toUpperCase();
    // CitizenID match retrieves payslips across all historical EmployeeCodes.
    // EmployeeCode is a fallback only for legacy payroll rows without CitizenID.
    const citizenMatch = keyCitizen && rowCitizen === keyCitizen;
    const legacyCodeMatch = !rowCitizen && !!aliasSet[rowCode];
    if (!citizenMatch && !legacyCodeMatch) continue;
    const item = payrollRowToObject_(values[i]);
    const month = normalizeSalaryMonth_(item.SalaryMonth);
    if (!month) continue;
    // Prefer a row with CitizenID populated when legacy duplicates exist.
    if (!byMonth[month] || (citizenMatch && !byMonth[month]._citizenMatch)) {
      item._citizenMatch = citizenMatch;
      byMonth[month] = item;
    }
  }
  const result = Object.keys(byMonth).map(function(month) {
    const item = byMonth[month];
    delete item._citizenMatch;
    return item;
  });
  result.sort(function(a, b) {
    return salaryMonthSortKey_(b.SalaryMonth) - salaryMonthSortKey_(a.SalaryMonth);
  });
  return result;
}

function getLatestPayrollForEmployee_(citizenID, employeeCode) {
  const history = getPayrollHistoryForEmployee_(citizenID, employeeCode);
  return history.length ? history[0] : null;
}

function salaryMonthSortKey_(value) {
  const m = normalizeSalaryMonth_(value).match(/^(\d{2})-(\d{4})$/);
  if (!m) return 0;
  return Number(m[2]) * 100 + Number(m[1]);
}

function normalizeSalaryMonth_(value) {
  if (value === null || value === undefined || value === '') {
    return '';
  }

  // Google Sheets may return a cell formatted as a date as a JavaScript Date.
  // Example: 2026-07-31T17:00:00.000Z is 2026-08-01 00:00 in Vietnam.
  // For payroll, always display/store the business month as MM-YYYY.
  if (Object.prototype.toString.call(value) === '[object Date]') {
    if (isNaN(value.getTime())) return '';
    return Utilities.formatDate(
      value,
      Session.getScriptTimeZone() || 'Asia/Ho_Chi_Minh',
      'MM-yyyy'
    );
  }

  const text = String(value).trim();

  // Already correct.
  if (/^\d{2}-\d{4}$/.test(text)) {
    return text;
  }

  // ISO date/time returned by an API or sheet value.
  const iso = new Date(text);
  if (!isNaN(iso.getTime()) && /T|Z|\d{4}-\d{2}-\d{2}/.test(text)) {
    return Utilities.formatDate(
      iso,
      Session.getScriptTimeZone() || 'Asia/Ho_Chi_Minh',
      'MM-yyyy'
    );
  }

  // Accept common textual forms such as 8-2026 / 08/2026.
  let m = text.match(/^(\d{1,2})[-\/]\s*(\d{4})$/);
  if (m) {
    return ('0' + m[1]).slice(-2) + '-' + m[2];
  }

  return text;
}

function payrollRowToObject_(row) {
  const result = {};

  PAYROLL_HEADERS.forEach(function(header, index) {
    if (header === 'SalaryMonth') {
      result[header] = normalizeSalaryMonth_(row[index]);
    } else {
      result[header] = row[index];
    }
  });

  return result;
}

function createSession_(
  username,
  role
) {
  const token =
    Utilities.getUuid().replace(/-/g, '') +
    Utilities.getUuid().replace(/-/g, '');

  const createdAt =
    new Date();

  const expiresAt =
    new Date(
      createdAt.getTime() +
      CONFIG.SESSION_SECONDS * 1000
    );

  const employeeKey =
    role === 'EMPLOYEE'
      ? username
      : '';

  const sheet =
    getSheet_(CONFIG.SHEETS.SESSIONS);

  sheet.appendRow([
    token,
    username,
    role,
    employeeKey,
    createdAt,
    expiresAt,
    true
  ]);

  return token;
}

function requireEmployeeSession_(token) {
  const session =
    findSession_(token);

  if (!session) {
    return null;
  }

  if (session.role !== 'EMPLOYEE') {
    return null;
  }

  return session;
}

function requireAdminSession_(token) {
  const session =
    findSession_(token);

  if (!session) {
    return null;
  }

  if (session.role !== 'ADMIN') {
    return null;
  }

  return session;
}

function resolveSessionCitizenID_(storedValue) {
  const value = String(storedValue || '').trim();
  if (!value) return '';
  const normalized = normalizeCitizenID_(value);
  if (/^\d{12}$/.test(normalized)) return normalized;
  const currentEmployee = findEmployeeByEmployeeCode_(value);
  if (currentEmployee && currentEmployee.citizenID) return currentEmployee.citizenID;
  const history = getSheet_(CONFIG.SHEETS.EMPLOYEE_CODE_HISTORY);
  const lastRow = history.getLastRow();
  if (lastRow > 1) {
    const rows = history.getRange(2, 1, lastRow - 1, 2).getDisplayValues();
    for (let i = 0; i < rows.length; i++) {
      if (String(rows[i][1] || '').trim().toUpperCase() === value.toUpperCase()) {
        return normalizeCitizenID_(rows[i][0]);
      }
    }
  }
  return '';
}

function findSession_(token) {
  if (!token) {
    return null;
  }

  const sheet =
    getSheet_(CONFIG.SHEETS.SESSIONS);

  const lastRow = sheet.getLastRow();

  if (lastRow <= 1) {
    return null;
  }

  const values = sheet
    .getRange(
      2,
      1,
      lastRow - 1,
      SESSION_HEADERS.length
    )
    .getValues();

  const now =
    new Date();

  for (let i = 0; i < values.length; i++) {
    if (
      String(values[i][0]) === token &&
      (
        values[i][6] === true ||
        String(values[i][6]).toLowerCase() === 'true'
      )
    ) {
      const expires =
        new Date(values[i][5]);

      if (
        isNaN(expires.getTime()) ||
        expires.getTime() <= now.getTime()
      ) {
        sheet.getRange(i + 2, 7).setValue(false);
        return null;
      }

      return {
        row: i + 2,
        token: token,
        username: String(values[i][1] || ''),
        role: String(values[i][2] || ''),
        citizenID: resolveSessionCitizenID_(values[i][3]),
        createdAt: values[i][4],
        expiresAt: values[i][5]
      };
    }
  }

  return null;
}

function findAdmin_(username) {
  const sheet =
    getSheet_(CONFIG.SHEETS.ADMINS);

  const lastRow = sheet.getLastRow();

  if (lastRow <= 1) {
    return null;
  }

  const values = sheet
    .getRange(
      2,
      1,
      lastRow - 1,
      ADMIN_HEADERS.length
    )
    .getValues();

  for (let i = 0; i < values.length; i++) {
    if (
      String(values[i][0]).trim() === username
    ) {
      return {
        row: i + 2,
        username: String(values[i][0]),
        passwordHash: String(values[i][1]),
        passwordSalt: String(values[i][2]),
        active:
          values[i][3] === true ||
          String(values[i][3]).toLowerCase() === 'true'
      };
    }
  }

  return null;
}

function createPasswordHash_(password) {
  const salt =
    Utilities.getUuid().replace(/-/g, '');

  const hash =
    hashPassword_(password, salt);

  return {
    salt: salt,
    hash: hash
  };
}

function hashPassword_(password, salt) {
  const input =
    String(salt) +
    ':' +
    String(password);

  const digest =
    Utilities.computeDigest(
      Utilities.DigestAlgorithm.SHA_256,
      input,
      Utilities.Charset.UTF_8
    );

  return digest
    .map(function(byte) {
      const value =
        byte < 0 ? byte + 256 : byte;

      return (
        value.toString(16).padStart(2, '0')
      );
    })
    .join('');
}

function verifyPassword_(
  password,
  hash,
  salt
) {
  if (!hash || !salt) {
    return false;
  }

  return (
    hashPassword_(password, salt) ===
    String(hash)
  );
}

function normalizeCitizenID_(value) {
  if (
    value === null ||
    value === undefined ||
    value === ''
  ) {
    return '';
  }

  let text =
    String(value).trim();

  if (
    /^\d+\.0+$/.test(text)
  ) {
    text =
      text.substring(
        0,
        text.indexOf('.')
      );
  }

  text =
    text.replace(/^'/, '');

  text =
    text.replace(/\s+/g, '');

  if (/^\d+$/.test(text)) {
    if (text.length < 12) {
      text =
        text.padStart(12, '0');
    }
  }

  return text;
}

function numberValue_(value) {
  if (value === null || value === undefined || value === '') {
    return 0;
  }

  if (typeof value === 'number') {
    return isFinite(value) ? value : 0;
  }

  let text = String(value)
    .replace(/\u00A0/g, ' ')
    .trim();

  if (!text) return 0;

  // Defensive handling for values produced by older VBA versions.
  // Accept .5 / -.5 as well as comma-decimal forms.
  if (/^-?\.[0-9]+$/.test(text)) {
    text = text.replace(/^(-?)\./, '$10.');
  }

  // If both separators exist, the last one is treated as the decimal
  // separator and the other one as a thousands separator.
  const comma = text.lastIndexOf(',');
  const dot = text.lastIndexOf('.');

  if (comma >= 0 && dot >= 0) {
    if (comma > dot) {
      text = text.replace(/\./g, '').replace(',', '.');
    } else {
      text = text.replace(/,/g, '');
    }
  } else if (comma >= 0) {
    // A single comma followed by 1-4 digits is normally a decimal value
    // in Vietnamese Excel exports; otherwise treat commas as grouping.
    const tail = text.substring(comma + 1);
    if (/^[0-9]{1,4}$/.test(tail)) {
      text = text.replace(',', '.');
    } else {
      text = text.replace(/,/g, '');
    }
  }

  if (/^-?\d+\.$/.test(text)) {
    text = text.slice(0, -1);
  }

  const number = Number(text);
  return isFinite(number) ? number : 0;
}

function writeAudit_(
  username,
  role,
  action,
  target,
  ip,
  details
) {
  const sheet =
    getSheet_(CONFIG.SHEETS.AUDIT);

  sheet.appendRow([
    nowString_(),
    username,
    role,
    action,
    target,
    ip,
    details
  ]);
}

function getSheet_(name) {
  const ss =
    SpreadsheetApp.openById(
      CONFIG.SPREADSHEET_ID
    );

  const sheet =
    ss.getSheetByName(name);

  if (!sheet) {
    throw new Error(
      'Sheet not found: ' + name
    );
  }

  return sheet;
}

function nowString_() {
  return Utilities.formatDate(
    new Date(),
    CONFIG.TIMEZONE,
    'dd/MM/yyyy HH:mm:ss'
  );
}

function parseRequest_(e) {
  if (!e || !e.postData) {
    return {};
  }

  let content = String(e.postData.contents || '');

  if (!content) {
    return {};
  }

  // Remove UTF-8 BOM and surrounding whitespace.
  content = content.replace(/^\uFEFF/, '').trim();

  // Repair a legacy VBA number serialization bug such as :.5 or :-.5.
  // JSON requires a leading zero (0.5 / -0.5). The regex only targets a
  // numeric token immediately after a JSON delimiter, not quoted text.
  content = content.replace(/([:\[,]\s*)(-?)\.([0-9]+)/g, function(_, prefix, sign, digits) { return prefix + sign + '0.' + digits; });

  // If a proxy/client added text around the JSON, keep only the JSON object.
  const first = content.indexOf('{');
  const last = content.lastIndexOf('}');

  if (first > 0 || last >= 0) {
    if (first >= 0 && last > first) {
      content = content.substring(first, last + 1);
    }
  }

  try {
    const parsed = JSON.parse(content);

    if (!parsed || typeof parsed !== 'object') {
      throw new Error('JSON root must be an object');
    }

    return parsed;
  } catch (error) {
    const message = String(error && error.message || error);
    throw new Error(
      'Invalid JSON request: ' + message +
      '. Prefix=' + content.substring(0, 500)
    );
  }
}

function jsonResponse_(data) {
  return ContentService
    .createTextOutput(
      JSON.stringify(data)
    )
    .setMimeType(
      ContentService.MimeType.JSON
    );
}
