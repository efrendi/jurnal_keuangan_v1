/**
 * 02_Auth.js
 * Multi-user authentication via 6-digit email OTP (SHA-256 hashed),
 * signed session tokens, live server-side permission checks, and Access Requests.
 */

const OTP_TTL_MS = 15 * 60 * 1000;        // 15 minutes
const SESSION_TTL_MS = 30 * 24 * 60 * 60 * 1000; // 30 days
const OTP_RESEND_COOLDOWN_SEC = 60;

function getBook_() {
  const id = PropertiesService.getScriptProperties().getProperty(PROP_KEYS.SPREADSHEET_ID);
  if (!id) throw new Error('DB_MISSING · Run bootstrapV1() first.');
  return SpreadsheetApp.openById(id);
}

function sha256Hex_(input) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(input), Utilities.Charset.UTF_8);
  return bytes.map(b => ((b < 0 ? b + 256 : b).toString(16)).padStart(2, '0')).join('');
}

function generateOtp6_() {
  const raw = Math.floor(100000 + Math.random() * 900000);
  return String(raw);
}

function sanitizePermissions_(input) {
  const out = getAllPermissionMap_(false);
  if (input && typeof input === 'object') {
    PERMISSIONS.forEach(p => {
      if (Object.prototype.hasOwnProperty.call(input, p)) {
        out[p] = Boolean(input[p]);
      }
    });
  }
  return out;
}

function sanitizeAllowedAccounts_(input) {
  if (!Array.isArray(input)) return [];
  return [...new Set(input.map(x => String(x || '').trim()).filter(Boolean))];
}

function parseJsonSafe_(raw, fallback) {
  try {
    const val = JSON.parse(String(raw || ''));
    return val === null || val === undefined ? fallback : val;
  } catch (e) {
    return fallback;
  }
}

function readUserRow_(row, rowNumber) {
  const role = String(row[3] || 'user');
  const perms = role === 'admin'
    ? getAllPermissionMap_(true)
    : sanitizePermissions_(parseJsonSafe_(row[5], {}));
  return {
    rowNumber,
    userId: String(row[0] || ''),
    email: String(row[1] || '').trim().toLowerCase(),
    displayName: String(row[2] || ''),
    role,
    status: String(row[4] || 'pending'),
    permissions: perms,
    allowedAccounts: sanitizeAllowedAccounts_(parseJsonSafe_(row[6], [])),
    otpHash: String(row[7] || ''),
    otpExpiresAt: String(row[8] || ''),
    invitedBy: String(row[9] || ''),
    invitedAt: String(row[10] || ''),
    verifiedAt: String(row[11] || ''),
    updatedAt: String(row[12] || '')
  };
}

function publicUser_(u) {
  return {
    userId: u.userId,
    email: u.email,
    displayName: u.displayName,
    role: u.role,
    status: u.status,
    permissions: u.permissions,
    allowedAccounts: u.allowedAccounts,
    invitedAt: u.invitedAt,
    verifiedAt: u.verifiedAt,
    updatedAt: u.updatedAt
  };
}

function findUserByEmail_(ss, email) {
  const target = String(email || '').trim().toLowerCase();
  if (!target) return null;
  const sh = ss.getSheetByName(TABS.USERS);
  const last = sh.getLastRow();
  if (last < 2) return null;
  const vals = sh.getRange(2, 1, last - 1, HEADERS[TABS.USERS].length).getValues();
  for (let i = 0; i < vals.length; i++) {
    if (String(vals[i][1] || '').trim().toLowerCase() === target) {
      return readUserRow_(vals[i], i + 2);
    }
  }
  return null;
}

function findUserById_(ss, userId) {
  const target = String(userId || '').trim();
  if (!target) return null;
  const sh = ss.getSheetByName(TABS.USERS);
  const last = sh.getLastRow();
  if (last < 2) return null;
  const vals = sh.getRange(2, 1, last - 1, HEADERS[TABS.USERS].length).getValues();
  for (let i = 0; i < vals.length; i++) {
    if (String(vals[i][0] || '').trim() === target) {
      return readUserRow_(vals[i], i + 2);
    }
  }
  return null;
}

function issueSessionToken_(user) {
  const secret = PropertiesService.getScriptProperties().getProperty(PROP_KEYS.SESSION_SECRET);
  if (!secret) throw new Error('SESSION_SECRET_MISSING');
  const payload = {
    uid: user.userId,
    email: user.email,
    exp: Date.now() + SESSION_TTL_MS
  };
  const body = Utilities.base64EncodeWebSafe(JSON.stringify(payload));
  const sig = sha256Hex_(body + '.' + secret);
  return body + '.' + sig;
}

function requireAuth_(sessionToken) {
  const token = String(sessionToken || '').trim();
  const parts = token.split('.');
  if (parts.length !== 2) throw new Error('AUTH_REQUIRED · Please sign in.');
  const [body, sig] = parts;
  const secret = PropertiesService.getScriptProperties().getProperty(PROP_KEYS.SESSION_SECRET);
  if (!secret || sha256Hex_(body + '.' + secret) !== sig) {
    throw new Error('AUTH_INVALID · Session is invalid.');
  }
  let payload;
  try {
    const raw = Utilities.newBlob(Utilities.base64DecodeWebSafe(body)).getDataAsString();
    payload = JSON.parse(raw);
  } catch (e) {
    throw new Error('AUTH_INVALID · Session payload corrupted.');
  }
  if (!payload || !payload.exp || Date.now() > Number(payload.exp)) {
    throw new Error('AUTH_EXPIRED · Please sign in again.');
  }

  // Always reload live user permissions from Users sheet so edits apply immediately
  const ss = getBook_();
  const user = findUserById_(ss, payload.uid);
  if (!user || user.status !== 'active') {
    throw new Error('AUTH_DENIED · Account is inactive or removed.');
  }
  return user;
}

function requireAdmin_(actor) {
  if (!actor || actor.role !== 'admin') {
    throw new Error('FORBIDDEN · Admin access required.');
  }
}

function requirePerm_(actor, perm) {
  if (!actor) throw new Error('AUTH_REQUIRED');
  if (actor.role === 'admin') return;
  if (ADMIN_ONLY_PERMISSIONS.includes(perm)) {
    throw new Error('FORBIDDEN · Admin-only action.');
  }
  if (!actor.permissions || !actor.permissions[perm]) {
    throw new Error('PERM_DENIED · Missing permission: ' + perm);
  }
}

function sendOtpEmail_(email, displayName, otp, purpose) {
  const subject = purpose === 'invite'
    ? '[' + APP_META.name + '] Confirm Your Email Access'
    : '[' + APP_META.name + '] Your Sign-In Verification Code';
  const body =
    'Hello ' + (displayName || email) + ',\n\n' +
    'Your 6-digit verification code for ' + APP_META.name + ' (' + APP_META.version + ') is:\n\n' +
    '    ' + otp + '\n\n' +
    'This code expires in 15 minutes. Do not share it with anyone.\n';
  MailApp.sendEmail({ to: email, subject, body });
}

function enforceOtpCooldown_(email) {
  const cache = CacheService.getScriptCache();
  const key = 'otp_cd_' + sha256Hex_(email);
  if (cache.get(key)) {
    throw new Error('RATE_LIMIT · Please wait 60 seconds before requesting another code.');
  }
  cache.put(key, '1', OTP_RESEND_COOLDOWN_SEC);
}

/* ==================== PUBLIC AUTH ENDPOINTS ==================== */

function requestLoginOtp_(email) {
  const cleanEmail = String(email || '').trim().toLowerCase();
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(cleanEmail)) {
    throw new Error('VALIDATION · Invalid email address.');
  }
  enforceOtpCooldown_(cleanEmail);

  const ss = getBook_();
  const user = findUserByEmail_(ss, cleanEmail);
  if (!user || user.status === 'disabled') {
    throw new Error('AUTH_NOT_INVITED · This email is not registered or has been disabled.');
  }

  const otp = generateOtp6_();
  const expiresAt = new Date(Date.now() + OTP_TTL_MS).toISOString();
  const sh = ss.getSheetByName(TABS.USERS);
  sh.getRange(user.rowNumber, 8, 1, 2).setValues([[sha256Hex_(cleanEmail + ':' + otp), expiresAt]]);
  sh.getRange(user.rowNumber, 13).setValue(new Date().toISOString());

  sendOtpEmail_(cleanEmail, user.displayName, otp, user.status === 'pending' ? 'invite' : 'login');
  return { sent: true, email: cleanEmail, status: user.status };
}

function confirmEmailOtp_(email, otpCode) {
  const cleanEmail = String(email || '').trim().toLowerCase();
  const code = String(otpCode || '').trim();
  if (!/^\d{6}$/.test(code)) {
    throw new Error('VALIDATION · Enter the 6-digit verification code.');
  }

  const ss = getBook_();
  const user = findUserByEmail_(ss, cleanEmail);
  if (!user || user.status === 'disabled') {
    throw new Error('AUTH_NOT_INVITED · Account not found or disabled.');
  }
  if (!user.otpHash || !user.otpExpiresAt || Date.now() > new Date(user.otpExpiresAt).getTime()) {
    throw new Error('OTP_EXPIRED · Verification code has expired. Request a new code.');
  }
  if (sha256Hex_(cleanEmail + ':' + code) !== user.otpHash) {
    throw new Error('OTP_INVALID · Incorrect verification code.');
  }

  const nowIso = new Date().toISOString();
  const sh = ss.getSheetByName(TABS.USERS);
  sh.getRange(user.rowNumber, 5).setValue('active');
  sh.getRange(user.rowNumber, 8, 1, 2).setValues([['', '']]);
  if (!user.verifiedAt) sh.getRange(user.rowNumber, 12).setValue(nowIso);
  sh.getRange(user.rowNumber, 13).setValue(nowIso);

  const refreshed = findUserById_(ss, user.userId);
  return {
    token: issueSessionToken_(refreshed),
    user: publicUser_(refreshed),
    meta: getVersionInfo_()
  };
}

/* ==================== ADMIN USER MANAGEMENT ==================== */

function listUsers_(actor) {
  requireAdmin_(actor);
  const ss = getBook_();
  const sh = ss.getSheetByName(TABS.USERS);
  const last = sh.getLastRow();
  if (last < 2) return [];
  const vals = sh.getRange(2, 1, last - 1, HEADERS[TABS.USERS].length).getValues();
  return vals.map((r, i) => publicUser_(readUserRow_(r, i + 2)));
}

function inviteUser_(actor, email, displayName, permissions, allowedAccounts) {
  requireAdmin_(actor);
  const cleanEmail = String(email || '').trim().toLowerCase();
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(cleanEmail)) {
    throw new Error('VALIDATION · Invalid email address.');
  }
  const ss = getBook_();
  if (findUserByEmail_(ss, cleanEmail)) {
    throw new Error('DUPLICATE · Email is already registered.');
  }

  const nowIso = new Date().toISOString();
  const otp = generateOtp6_();
  const expiresAt = new Date(Date.now() + OTP_TTL_MS).toISOString();
  const cleanPerms = sanitizePermissions_(permissions);
  const cleanAccounts = sanitizeAllowedAccounts_(allowedAccounts);
  const userId = Utilities.getUuid();

  const row = [
    userId,
    cleanEmail,
    String(displayName || cleanEmail.split('@')[0]).trim(),
    'user',
    'pending',
    JSON.stringify(cleanPerms),
    JSON.stringify(cleanAccounts),
    sha256Hex_(cleanEmail + ':' + otp),
    expiresAt,
    actor.email,
    nowIso,
    '',
    nowIso
  ];
  ss.getSheetByName(TABS.USERS).appendRow(row);
  sendOtpEmail_(cleanEmail, row[2], otp, 'invite');
  return publicUser_(findUserById_(ss, userId));
}

function updateUserPermissions_(actor, userId, permissions, allowedAccounts, status) {
  requireAdmin_(actor);
  const ss = getBook_();
  const user = findUserById_(ss, userId);
  if (!user) throw new Error('NOT_FOUND · User not found.');
  if (user.role === 'admin') throw new Error('FORBIDDEN · Cannot downgrade Super Admin.');

  const sh = ss.getSheetByName(TABS.USERS);
  const nowIso = new Date().toISOString();
  if (permissions) {
    sh.getRange(user.rowNumber, 6).setValue(JSON.stringify(sanitizePermissions_(permissions)));
  }
  if (allowedAccounts !== undefined) {
    sh.getRange(user.rowNumber, 7).setValue(JSON.stringify(sanitizeAllowedAccounts_(allowedAccounts)));
  }
  if (status && ['active', 'pending', 'disabled'].includes(status)) {
    sh.getRange(user.rowNumber, 5).setValue(status);
  }
  sh.getRange(user.rowNumber, 13).setValue(nowIso);
  return publicUser_(findUserById_(ss, userId));
}

/* ==================== ACCESS REQUEST FLOW ==================== */

function submitAccessRequest_(actor, requestedPerms, reason) {
  if (!actor) throw new Error('AUTH_REQUIRED');
  if (actor.role === 'admin') throw new Error('NOT_NEEDED · Admin already has full access.');

  const permsList = Array.isArray(requestedPerms)
    ? [...new Set(requestedPerms.filter(p => PERMISSIONS.includes(p)))]
    : [];
  if (!permsList.length) {
    throw new Error('VALIDATION · Select at least one permission to request.');
  }

  const ss = getBook_();
  const requestId = Utilities.getUuid();
  const nowIso = new Date().toISOString();
  const cleanReason = String(reason || '').trim().slice(0, 500);

  ss.getSheetByName(TABS.ACCESS_REQUESTS).appendRow([
    requestId,
    actor.userId,
    actor.email,
    JSON.stringify(permsList),
    cleanReason,
    'pending',
    '',
    '',
    '',
    nowIso
  ]);

  const adminEmail = PropertiesService.getScriptProperties().getProperty(PROP_KEYS.ADMIN_EMAIL);
  if (adminEmail) {
    MailApp.sendEmail({
      to: adminEmail,
      subject: '[' + APP_META.name + '] Access Request from ' + actor.email,
      body:
        actor.displayName + ' (' + actor.email + ') requested permissions:\n' +
        '- ' + permsList.join('\n- ') + '\n\n' +
        'Reason: ' + (cleanReason || '-') + '\n\n' +
        'Open the app > User Management to Approve or Reject.'
    });
  }
  return { requestId, status: 'pending', requestedPerms: permsList };
}

function listAccessRequests_(actor) {
  const ss = getBook_();
  const sh = ss.getSheetByName(TABS.ACCESS_REQUESTS);
  const last = sh.getLastRow();
  if (last < 2) return [];
  const vals = sh.getRange(2, 1, last - 1, HEADERS[TABS.ACCESS_REQUESTS].length).getValues();
  return vals
    .map(r => ({
      requestId: String(r[0] || ''),
      userId: String(r[1] || ''),
      email: String(r[2] || ''),
      requestedPerms: parseJsonSafe_(r[3], []),
      reason: String(r[4] || ''),
      status: String(r[5] || 'pending'),
      reviewedBy: String(r[6] || ''),
      reviewedAt: String(r[7] || ''),
      reviewNote: String(r[8] || ''),
      createdAt: String(r[9] || '')
    }))
    .filter(item => actor.role === 'admin' || item.userId === actor.userId)
    .reverse();
}

function reviewAccessRequest_(actor, requestId, decision, reviewNote) {
  requireAdmin_(actor);
  if (!['approved', 'rejected'].includes(decision)) {
    throw new Error('VALIDATION · Decision must be approved or rejected.');
  }
  const ss = getBook_();
  const sh = ss.getSheetByName(TABS.ACCESS_REQUESTS);
  const last = sh.getLastRow();
  if (last < 2) throw new Error('NOT_FOUND · Request not found.');
  const vals = sh.getRange(2, 1, last - 1, HEADERS[TABS.ACCESS_REQUESTS].length).getValues();

  let rowIdx = -1;
  for (let i = 0; i < vals.length; i++) {
    if (String(vals[i][0]) === String(requestId)) { rowIdx = i; break; }
  }
  if (rowIdx === -1) throw new Error('NOT_FOUND · Request not found.');

  const row = vals[rowIdx];
  if (String(row[5]) !== 'pending') {
    throw new Error('ALREADY_REVIEWED · Request was already processed.');
  }

  const nowIso = new Date().toISOString();
  const note = String(reviewNote || '').trim().slice(0, 300);
  sh.getRange(rowIdx + 2, 6, 1, 4).setValues([[decision, actor.email, nowIso, note]]);

  if (decision === 'approved') {
    const user = findUserById_(ss, row[1]);
    if (user && user.role !== 'admin') {
      const merged = Object.assign({}, user.permissions);
      const reqPerms = parseJsonSafe_(row[3], []);
      reqPerms.forEach(p => { if (PERMISSIONS.includes(p)) merged[p] = true; });
      const uSh = ss.getSheetByName(TABS.USERS);
      uSh.getRange(user.rowNumber, 6).setValue(JSON.stringify(merged));
      uSh.getRange(user.rowNumber, 13).setValue(nowIso);
    }
  }
  return { requestId, status: decision };
}
