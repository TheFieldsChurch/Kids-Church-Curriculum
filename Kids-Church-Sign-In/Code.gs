const TIME_ZONE = 'Australia/Sydney';
// Use the original tabs supplied by the church, regardless of their displayed names.
const ORIGINAL_SPREADSHEET_ID = '1CCmCcvtFc0IfFw7wF7IFtHERD8ruDWB3gy72N13QFy0';
const ORIGINAL_TAB_IDS = { 'Kids Church Register': 1731272212, 'Kids Church Attendance': 531397003 };
const REGISTER_HEADERS = ['Child ID', 'Child name', 'Date of birth', 'Age', 'Parent or guardian', 'Contact number', 'Medical notes', 'Archived', 'Has allergies', 'Allergy details'];
const ATTENDANCE_HEADERS = ['Service date', 'Child ID', 'Child name', 'Signed in at', 'Signed out at'];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Kids Church Sign-In | The Fields Church')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function attendanceRequest(request) {
  if (!request || typeof request.action !== 'string') throw new Error('Missing attendance action.');
  const action = request.action;
  requireLeaderAccess_(request.leaderToken);
  const sheetId = PropertiesService.getScriptProperties().getProperty('ATTENDANCE_SPREADSHEET_ID');
  if (!sheetId) throw new Error('The attendance spreadsheet has not been configured.');
  const book = SpreadsheetApp.openById(sheetId);
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const register = openTab_(book, 'Kids Church Register', REGISTER_HEADERS);
    const attendance = openTab_(book, 'Kids Church Attendance', ATTENDANCE_HEADERS);
    const now = new Date();
    const day = Utilities.formatDate(now, TIME_ZONE, 'yyyy-MM-dd');
    if (action !== 'getAll' && request.day !== day) {
      throw new Error('The service date has changed. Refresh attendance before trying again.');
    }

    let children = readRegister_(register);
    let today = readDay_(attendance, day);
    const id = request.registryId || request.id;
    let child = children.find(entry => entry.id === id && !entry.archived);
    let message = '';

    switch (action) {
      case 'getAll':
        if (attendance.matrixSheet) {
          const column = matrixDateColumn_(attendance.matrixSheet, day, false);
          if (column) formatMatrixDateColumn_(attendance.matrixSheet, column);
        }
        break;
      case 'getLabels': {
        if (!Array.isArray(request.registryIds) || !request.registryIds.length ||
            request.registryIds.some(id => typeof id !== 'string')) {
          throw new Error('Select at least one child to print.');
        }
        const visits = snapshot_(children, today, day, '').today;
        const labels = [...new Set(request.registryIds)].map(id => {
          const visit = visits.find(entry => entry.registryId === id);
          if (!visit) throw new Error('Refresh attendance before printing this child’s label.');
          const { name, dob, age, guardian, contact } = visit;
          return { name, dob, age, guardian, contact };
        });
        return { success: true, labels };
      }
      case 'addChild':
      case 'addAndSignIn': {
        const details = details_(request, day);
        child = children.find(entry => !entry.archived && entry.dob === details.dob &&
          entry.name.toLowerCase() === details.name.toLowerCase() &&
          entry.guardian.toLowerCase() === details.guardian.toLowerCase());
        if (!child) {
          child = { ...details, id: Utilities.getUuid(), archived: false };
          register.appendRow(registerValues_(child));
        } else if (action === 'addChild') {
          throw new Error('This child is already registered. Open their record to edit it.');
        }
        if (action === 'addAndSignIn') signIn_(attendance, today, child, day, now);
        message = child.name + (action === 'addAndSignIn' ? ' signed in.' : ' added to the register.');
        break;
      }
      case 'signIn':
        requireChild_(child);
        signIn_(attendance, today, child, day, now);
        message = child.name + ' signed in.';
        break;
      case 'signOutAll': {
        const present = today.filter(entry => !entry.out);
        if (attendance.matrixSheet) {
          present.forEach(visit => signOutVisit_(attendance, visit, day, now));
        } else if (present.length) {
          attendance.getRangeList(present.map(entry => 'E' + entry.row))
            .setValue(now).setNumberFormat('hh:mm am/pm');
        }
        message = present.length ? present.length + ' children signed out.' : 'Everyone is already signed out.';
        break;
      }
      case 'signOut': {
        requireChild_(child);
        const visit = today.find(entry => entry.registryId === child.id);
        if (!visit) throw new Error('This child has no sign-in for today.');
        signOutVisit_(attendance, visit, day, now);
        message = child.name + ' signed out.';
        break;
      }
      case 'updateChild':
        requireChild_(child);
        register.getRange(child.row, 1, 1, REGISTER_HEADERS.length)
          .setValues([registerValues_({ ...child, ...details_(request, day, child) })]);
        message = 'Details saved.';
        break;
      case 'removeChild':
        requireChild_(child);
        if (today.some(entry => entry.registryId === child.id && !entry.out)) {
          throw new Error('Sign this child out before removing them from the register.');
        }
        register.getRange(child.row, 8).setValue(true);
        message = child.name + ' removed from the register.';
        break;
      default:
        throw new Error('Unknown attendance action.');
    }
    if (action !== 'getAll') {
      SpreadsheetApp.flush();
      children = readRegister_(register);
      today = readDay_(attendance, day);
    }
    return snapshot_(children, today, day, message);
  } finally {
    try {
      SpreadsheetApp.flush();
    } finally {
      lock.releaseLock();
    }
  }
}

function parentFindFamily(request) {
  const message = 'Unable to find a family with those details. Check the surname and registered contact number, or speak to a leader.';
  const lock = LockService.getScriptLock();
  try {
    const surname = normaliseName_(text_(request && request.surname, 120));
    const contact = normaliseContact_(text_(request && request.contact, 50));
    if (!surname || contact.length < 8) return { success: false, message };
    lock.waitLock(15000);
    if (!recordParentAttempt_(contact)) return { success: false, message };
    const sheetId = PropertiesService.getScriptProperties().getProperty('ATTENDANCE_SPREADSHEET_ID');
    if (!sheetId) return { success: false, message };
    const book = SpreadsheetApp.openById(sheetId);
    const register = openTab_(book, 'Kids Church Register', REGISTER_HEADERS);
    const children = readRegister_(register).filter(child => !child.archived &&
      normaliseContact_(child.contact) === contact &&
      (familySurnameMatches_(child.name, surname) || familySurnameMatches_(child.guardian, surname)));
    if (!children.length) return { success: false, message };
    const day = Utilities.formatDate(new Date(), TIME_ZONE, 'yyyy-MM-dd');
    const today = readDay_(openTab_(book, 'Kids Church Attendance', ATTENDANCE_HEADERS), day);
    const members = children.map(child => ({ ref: Utilities.getUuid(), childId: child.id,
      identity: parentIdentity_(child), requiredFields: missingRequiredFields_(child) }));
    const familyToken = Utilities.getUuid() + Utilities.getUuid();
    const session = { members, day, expiresAt: Date.now() + 10 * 60 * 1000 };
    CacheService.getScriptCache().put('parent-family:' + familyToken, JSON.stringify(session), 600);
    return { success: true, familyToken, children: children.map((child, index) => {
      const visit = today.find(entry => entry.registryId === child.id);
      return { ref: members[index].ref, name: child.name, requiredFields: members[index].requiredFields,
        status: visit ? (visit.out ? 'out' : 'in') : 'none' };
    }), message: 'Select the children attending today, then sign them in together.' };
  } catch (error) {
    return { success: false, message };
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

function parentSignInFamily(request) {
  const message = 'Could not complete family sign-in. Please try again or speak to a leader.';
  const lock = LockService.getScriptLock();
  try {
    const token = request && request.familyToken;
    if (typeof token !== 'string' || !token || token.length > 150) return { success: false, restart: true, message };
    lock.waitLock(15000);
    const saved = CacheService.getScriptCache().get('parent-family:' + token);
    if (!saved) return { success: false, restart: true, message: 'Please find your family again to continue.' };
    const session = JSON.parse(saved);
    const day = Utilities.formatDate(new Date(), TIME_ZONE, 'yyyy-MM-dd');
    if (session.expiresAt <= Date.now() || session.day !== day) {
      return { success: false, restart: true, message: 'Please find your family again to continue.' };
    }
    if (!Array.isArray(request.selected) || !request.selected.length ||
        request.selected.some(ref => typeof ref !== 'string')) {
      return { success: false, message: 'Select at least one child to sign in.' };
    }
    const selected = [...new Set(request.selected)].map(ref => session.members.find(member => member.ref === ref));
    if (selected.some(member => !member)) return { success: false, restart: true, message };
    const sheetId = PropertiesService.getScriptProperties().getProperty('ATTENDANCE_SPREADSHEET_ID');
    if (!sheetId) return { success: false, message };
    const book = SpreadsheetApp.openById(sheetId);
    const register = openTab_(book, 'Kids Church Register', REGISTER_HEADERS);
    const children = readRegister_(register);
    const plans = [];
    for (const member of selected) {
      const child = children.find(entry => entry.id === member.childId && !entry.archived);
      if (!child || parentIdentity_(child) !== member.identity) return { success: false, restart: true, message };
      const supplied = request.details && request.details[member.ref];
      try {
        plans.push({ child, updated: completeMissingDetails_(child, member.requiredFields, supplied || {}, day) });
      } catch (validation) {
        return { success: false, message: child.name + ': ' + validation.message };
      }
    }
    const attendance = openTab_(book, 'Kids Church Attendance', ATTENDANCE_HEADERS);
    const today = readDay_(attendance, day);
    if (plans.some(plan => today.some(visit => visit.registryId === plan.child.id && visit.out))) {
      return { success: false, message: 'A selected child has already signed out today. Please speak to a leader.' };
    }
    const timestamp = new Date();
    for (const plan of plans) {
      if (plan.updated !== plan.child) {
        register.getRange(plan.child.row, 1, 1, REGISTER_HEADERS.length).setValues([registerValues_(plan.updated)]);
      }
      signIn_(attendance, today, plan.updated, day, timestamp);
    }
    SpreadsheetApp.flush();
    return { success: true, message: plans.length + (plans.length === 1 ? ' child signed in.' : ' children signed in.') +
      ' Please see a leader for the name tags.' };
  } catch (error) {
    return { success: false, message };
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

function parentRegisterFamily(request) {
  const message = 'Could not save the new children. Please try again or speak to a leader.';
  const lock = LockService.getScriptLock();
  try {
    const registrationId = request && request.registrationId;
    if (typeof registrationId !== 'string' || !/^[a-z0-9_-]{16,100}$/i.test(registrationId) ||
        !Array.isArray(request.children) || !request.children.length || request.children.length > 20) {
      return { success: false, message };
    }
    const day = Utilities.formatDate(new Date(), TIME_ZONE, 'yyyy-MM-dd');
    const plans = [];
    try {
      for (const child of request.children) {
        if (!child || typeof child.ref !== 'string' || !/^[a-z0-9_-]{16,100}$/i.test(child.ref)) {
          throw new Error('Please reload the new-family form and try again.');
        }
        const details = details_({ ...child, guardian: request.guardian, contact: request.contact }, day);
        if (normaliseContact_(details.contact).length < 8) throw new Error('Enter a valid parent / guardian contact number.');
        const id = 'parent-' + leaderPinFingerprint_(registrationId + '|' + child.ref).replace(/=+$/, '');
        plans.push({ ...details, id, archived: false });
      }
      if (new Set(plans.map(child => child.id)).size !== plans.length ||
          new Set(plans.map(child => normaliseName_(child.name))).size !== plans.length) {
        throw new Error('Enter each child once in the new-family form.');
      }
    } catch (validation) {
      return { success: false, message: validation.message };
    }
    lock.waitLock(15000);
    if (!recordParentAttempt_(normaliseContact_(request.contact))) return { success: false, message };
    const sheetId = PropertiesService.getScriptProperties().getProperty('ATTENDANCE_SPREADSHEET_ID');
    if (!sheetId) return { success: false, message };
    const book = SpreadsheetApp.openById(sheetId);
    const register = openTab_(book, 'Kids Church Register', REGISTER_HEADERS);
    const existing = readRegister_(register);
    // Validate the entire family before appending any new records.
    for (const child of plans) {
      const prior = existing.find(entry => entry.id === child.id);
      if (prior && (prior.archived || parentIdentity_(prior) !== parentIdentity_(child) || prior.dob !== child.dob ||
          normaliseName_(prior.guardian) !== normaliseName_(child.guardian) ||
          prior.allergyStatus !== child.allergyStatus || prior.allergyDetails !== child.allergyDetails || prior.medical !== child.medical)) {
        return { success: false, message: 'Some details have already been saved. Please use family sign-in or speak to a leader to update them.' };
      }
      if (existing.some(entry => entry.id !== child.id && normaliseName_(entry.name) === normaliseName_(child.name) &&
          normaliseContact_(entry.contact) === normaliseContact_(child.contact))) {
        return { success: false, message: 'A child is already registered with those details. Please use family sign-in or speak to a leader.' };
      }
    }
    const attendance = openTab_(book, 'Kids Church Attendance', ATTENDANCE_HEADERS);
    const today = readDay_(attendance, day);
    if (plans.some(child => today.some(visit => visit.registryId === child.id && visit.out))) {
      return { success: false, message: 'A child has already signed out today. Please speak to a leader.' };
    }
    const timestamp = new Date();
    for (const child of plans) {
      if (!existing.some(entry => entry.id === child.id)) register.appendRow(registerValues_(child));
      signIn_(attendance, today, child, day, timestamp);
    }
    SpreadsheetApp.flush();
    return { success: true, message: plans.length + (plans.length === 1 ? ' child registered and signed in.' : ' children registered and signed in.') +
      ' Please see a leader for the name tags.' };
  } catch (error) {
    return { success: false, message };
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

function familySurnameMatches_(name, surname) {
  const full = normaliseName_(name);
  return full === surname || full.endsWith(' ' + surname);
}

function recordParentAttempt_(contact) {
  const cache = CacheService.getScriptCache();
  const key = 'parent-attempts:' + leaderPinFingerprint_(contact);
  const now = Date.now();
  const saved = cache.get(key);
  let attempts = saved ? JSON.parse(saved) : { startedAt: now, count: 0 };
  if (now - attempts.startedAt >= 15 * 60 * 1000) attempts = { startedAt: now, count: 0 };
  if (attempts.count >= 10) return false;
  attempts.count++;
  cache.put(key, JSON.stringify(attempts), 900);
  return true;
}

function completeMissingDetails_(child, allowedFields, supplied, day) {
  const currentMissing = missingRequiredFields_(child);
  const patch = {};
  allowedFields.forEach(field => {
    if (currentMissing.includes(field)) patch[field] = supplied[field];
  });
  if (patch.allergyStatus === 'yes') patch.allergyDetails = supplied.allergyDetails;
  const updated = Object.keys(patch).length ? { ...child, ...details_({ ...child, ...patch }, day, child) } : child;
  if (missingRequiredFields_(updated).length) throw new Error('Please complete all required details.');
  return updated;
}

function parentSignIn(request) {
  const message = 'Unable to sign in with those details. Please speak to a Kids Church leader.';
  const lock = LockService.getScriptLock();
  try {
    const name = text_(request && request.name, 120);
    const contact = normaliseContact_(text_(request && request.contact, 50));
    if (!name || contact.length < 8) return { success: false, message };
    lock.waitLock(15000);
    if (!recordParentAttempt_(contact)) return { success: false, message };
    const cache = CacheService.getScriptCache();
    const now = Date.now();
    const sheetId = PropertiesService.getScriptProperties().getProperty('ATTENDANCE_SPREADSHEET_ID');
    if (!sheetId) return { success: false, message };
    const book = SpreadsheetApp.openById(sheetId);
    const register = openTab_(book, 'Kids Church Register', REGISTER_HEADERS);
    const children = readRegister_(register).filter(child => !child.archived &&
      normaliseName_(child.name) === normaliseName_(name) && normaliseContact_(child.contact) === contact);
    if (children.length !== 1) return { success: false, message };
    const child = children[0];
    const requiredFields = missingRequiredFields_(child);
    if (requiredFields.length) {
      const updateToken = Utilities.getUuid() + Utilities.getUuid();
      const session = { childId: child.id, identity: parentIdentity_(child), requiredFields,
        expiresAt: now + 10 * 60 * 1000, day: Utilities.formatDate(new Date(), TIME_ZONE, 'yyyy-MM-dd') };
      cache.put('parent-update:' + updateToken, JSON.stringify(session), 600);
      return { success: false, needsDetails: true, updateToken, requiredFields,
        message: 'Please complete the required details below to finish signing in.' };
    }
    const attendance = openTab_(book, 'Kids Church Attendance', ATTENDANCE_HEADERS);
    const timestamp = new Date();
    const day = Utilities.formatDate(timestamp, TIME_ZONE, 'yyyy-MM-dd');
    signIn_(attendance, readDay_(attendance, day), child, day, timestamp);
    SpreadsheetApp.flush();
    return parentSignInConfirmation_();
  } catch (error) {
    return { success: false, message };
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

function parentCompleteSignIn(request) {
  const message = 'Unable to complete sign-in. Please try signing in again or speak to a leader.';
  const lock = LockService.getScriptLock();
  try {
    const token = request && request.updateToken;
    if (typeof token !== 'string' || !token || token.length > 150) return { success: false, message };
    lock.waitLock(15000);
    const cache = CacheService.getScriptCache();
    const key = 'parent-update:' + token;
    const saved = cache.get(key);
    if (!saved) return { success: false, message };
    const session = JSON.parse(saved);
    if (session.expiresAt <= Date.now() || session.day !== Utilities.formatDate(new Date(), TIME_ZONE, 'yyyy-MM-dd')) return { success: false, message };
    if (session.completed) return parentSignInConfirmation_();
    const sheetId = PropertiesService.getScriptProperties().getProperty('ATTENDANCE_SPREADSHEET_ID');
    if (!sheetId) return { success: false, message };
    const book = SpreadsheetApp.openById(sheetId);
    const register = openTab_(book, 'Kids Church Register', REGISTER_HEADERS);
    const child = readRegister_(register).find(entry => entry.id === session.childId && !entry.archived);
    if (!child || parentIdentity_(child) !== session.identity) return { success: false, message };
    const timestamp = new Date();
    const day = Utilities.formatDate(timestamp, TIME_ZONE, 'yyyy-MM-dd');
    let updated;
    try {
      updated = completeMissingDetails_(child, session.requiredFields, request.details || {}, day);
    } catch (validation) {
      return { success: false, message: validation.message };
    }
    const attendance = openTab_(book, 'Kids Church Attendance', ATTENDANCE_HEADERS);
    const today = readDay_(attendance, day);
    if (today.some(entry => entry.registryId === child.id && entry.out)) return { success: false, message };
    register.getRange(child.row, 1, 1, REGISTER_HEADERS.length).setValues([registerValues_(updated)]);
    signIn_(attendance, today, updated, day, timestamp);
    SpreadsheetApp.flush();
    session.completed = true;
    cache.put(key, JSON.stringify(session), Math.max(1, Math.ceil((session.expiresAt - Date.now()) / 1000)));
    return parentSignInConfirmation_();
  } catch (error) {
    return { success: false, message };
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

function parentSignInConfirmation_() {
  return { success: true, message: 'Sign-in saved. Please see a leader for your child’s name tag.' };
}

function parentIdentity_(child) {
  return leaderPinFingerprint_(child.id + '|' + normaliseName_(child.name) + '|' + normaliseContact_(child.contact));
}

function missingRequiredFields_(child) {
  const fields = ['guardian', 'contact'].filter(field => !String(child[field] || '').trim());
  const day = Utilities.formatDate(new Date(), TIME_ZONE, 'yyyy-MM-dd');
  if (!validBirthDate_(child.dob, day)) fields.unshift('dob');
  if (!['yes', 'no'].includes(child.allergyStatus)) fields.push('allergyStatus');
  if (child.allergyStatus === 'yes' && !String(child.allergyDetails || '').trim()) fields.push('allergyDetails');
  return fields;
}

function normaliseName_(value) {
  return value.normalize('NFKC').trim().replace(/\s+/g, ' ').toLowerCase();
}

function normaliseContact_(value) {
  let digits = value.replace(/\D/g, '');
  if (/^61\d{9}$/.test(digits)) digits = '0' + digits.slice(2);
  // Some imported Australian mobile numbers lost their leading zero in Sheets.
  if (/^4\d{8}$/.test(digits)) digits = '0' + digits;
  return digits;
}

function authoriseLeader(pin) {
  const configuredPin = PropertiesService.getScriptProperties().getProperty('LEADER_PRINT_PIN');
  if (!configuredPin || configuredPin.length < 6) {
    throw new Error('Set LEADER_PRINT_PIN to a PIN of at least six characters in Apps Script settings.');
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const properties = PropertiesService.getScriptProperties();
    const now = Date.now();
    const saved = properties.getProperty('leaderAccessAttempts');
    let attempts = saved ? JSON.parse(saved) : { startedAt: now, count: 0 };
    if (now - attempts.startedAt >= 15 * 60 * 1000) attempts = { startedAt: now, count: 0 };
    if (attempts.count >= 5) {
      throw new Error('Too many incorrect PIN attempts. Wait 15 minutes before trying again.');
    }
    if (typeof pin !== 'string' || pin !== configuredPin) {
      attempts.count++;
      properties.setProperty('leaderAccessAttempts', JSON.stringify(attempts));
      throw new Error('Incorrect leader PIN.');
    }
    properties.deleteProperty('leaderAccessAttempts');
    const token = Utilities.getUuid() + Utilities.getUuid();
    const expiresAt = now + 60 * 60 * 1000;
    const session = { fingerprint: leaderPinFingerprint_(configuredPin), expiresAt };
    CacheService.getScriptCache().put('leader-access:' + token, JSON.stringify(session), 3600);
    return { token, expiresAt };
  } finally {
    lock.releaseLock();
  }
}

function lockLeaderAccess(token) {
  if (typeof token === 'string' && token && token.length <= 150) CacheService.getScriptCache().remove('leader-access:' + token);
}

function requireLeaderAccess_(token) {
  const configuredPin = PropertiesService.getScriptProperties().getProperty('LEADER_PRINT_PIN');
  const saved = typeof token === 'string' && token && token.length <= 150 ? CacheService.getScriptCache().get('leader-access:' + token) : null;
  const session = saved ? JSON.parse(saved) : null;
  if (!configuredPin || configuredPin.length < 6 || !session || session.expiresAt <= Date.now() ||
      session.fingerprint !== leaderPinFingerprint_(configuredPin)) {
    throw new Error('Leader access is locked. Enter your PIN again.');
  }
}

function leaderPinFingerprint_(pin) {
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, pin));
}

function openTab_(book, name, headers) {
  if (book.getId() !== ORIGINAL_SPREADSHEET_ID) {
    throw new Error('Set ATTENDANCE_SPREADSHEET_ID to the original church attendance spreadsheet ID.');
  }
  const tabId = ORIGINAL_TAB_IDS[name];
  if (tabId === undefined) throw new Error('Unknown attendance tab.');
  const sheet = book.getSheetById(tabId);
  if (!sheet) throw new Error('The original ' + name + ' tab is missing. Restore it before continuing.');
  if (name === 'Kids Church Attendance' && sheet.getLastRow() > 0) {
    const first = sheet.getRange(1, 1, 1, 5).getValues()[0];
    if (first.every((value, index) => String(value).trim() === MATRIX_HEADERS[index])) return { matrixSheet: sheet };
  }
  if (sheet.getMaxColumns() < headers.length) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), headers.length - sheet.getMaxColumns());
  }
  const heading = sheet.getRange(1, 1, 1, headers.length);
  if (sheet.getLastRow() === 0) {
    heading.setValues([headers]).setFontWeight('bold');
    sheet.setFrozenRows(1);
    sheet.autoResizeColumns(1, headers.length);
  } else {
    const current = heading.getValues()[0];
    const originalRegister = name === 'Kids Church Register' &&
      current.slice(0, 8).every((value, index) => value === headers[index]) &&
      current.slice(8).every(value => value === '');
    if (originalRegister) heading.setValues([headers]).setFontWeight('bold');
    else if (current.some((value, index) => value !== headers[index])) {
      throw new Error('Check the column headings on the ' + name + ' tab.');
    }
  }
  return sheet;
}

function readRegister_(sheet) {
  if (sheet.getLastRow() < 2) return [];
  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, REGISTER_HEADERS.length).getValues();
  return values.map(([id, name, dob, age, guardian, contact, medical, archived, allergyStatus, allergyDetails], index) => ({
    row: index + 2,
    id: String(id), name: String(name), dob: dateKey_(dob), age: String(age),
    guardian: String(guardian), contact: String(contact), medical: String(medical),
    archived: archived === true,
    allergyStatus: ['yes', 'no'].includes(String(allergyStatus || '').toLowerCase()) ? String(allergyStatus).toLowerCase() : '',
    allergyDetails: String(allergyDetails || '')
  })).filter(child => child.id && child.name);
}

function readDay_(sheet, day) {
  if (sheet.matrixSheet) return readMatrixDay_(sheet.matrixSheet, day);
  if (sheet.getLastRow() < 2) return [];
  const dates = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1);
  // Search the date column so attendance history can stay in one tab.
  const rows = dates.createTextFinder(day).matchEntireCell(true).findAll()
    .map(cell => cell.getRow()).sort((left, right) => left - right);
  if (!rows.length) return [];
  const first = rows[0];
  const values = sheet.getRange(first, 1, rows[rows.length - 1] - first + 1, ATTENDANCE_HEADERS.length).getValues();
  return rows.map(row => {
    const [, registryId, name, timeIn, timeOut] = values[row - first];
    return {
      row, registryId: String(registryId), name: String(name),
      timeIn: displayTime_(timeIn), timeOut: displayTime_(timeOut), out: !!timeOut
    };
  });
}

function signIn_(sheet, today, child, day, now) {
  if (sheet.matrixSheet) return signInMatrix_(sheet.matrixSheet, today, child, day, now);
  const visit = today.find(entry => entry.registryId === child.id);
  if (visit) {
    if (visit.out) throw new Error('This child has already signed out today.');
    return;
  }
  sheet.appendRow([literal_(day), child.id, literal_(child.name), now, '']);
  sheet.getRange(sheet.getLastRow(), 4, 1, 2).setNumberFormat('hh:mm am/pm');
}

function snapshot_(children, today, day, message) {
  const byId = new Map(children.map(({ row, ...child }) => [child.id, child]));
  return {
    success: true, day, message,
    registry: [...byId.values()].filter(child => !child.archived),
    today: today.map(({ row, column, out, ...visit }) => {
      const child = byId.get(visit.registryId);
      return { ...child, ...visit, status: out ? 'out' : 'in' };
    })
  };
}

function details_(request, day, existing) {
  const name = text_(request.name, 120);
  const dob = text_(request.dob, 10);
  const guardian = text_(request.guardian, 120);
  const contact = text_(request.contact, 50);
  const medical = text_(request.medical, 500);
  const allergyStatus = request.allergyStatus === undefined && existing ? existing.allergyStatus : request.allergyStatus;
  const allergyDetails = allergyStatus === 'no' ? '' : text_(request.allergyDetails === undefined && existing ? existing.allergyDetails : request.allergyDetails, 500);
  if (!['yes', 'no'].includes(allergyStatus)) throw new Error('Answer whether the child has any allergies.');
  if (allergyStatus === 'yes' && !allergyDetails) throw new Error('Enter the child’s allergy details.');
  if (!name || !guardian || !contact) throw new Error('Enter the child’s name, guardian and contact number.');
  if (dob || !existing || existing.dob) {
    if (!validBirthDate_(dob, day)) {
      throw new Error('Enter a valid date of birth.');
    }
  }
  const age = dob ? Number(day.slice(0, 4)) - Number(dob.slice(0, 4)) -
    (day.slice(5) < dob.slice(5) ? 1 : 0) : existing.age;
  return { name, dob, age, guardian, contact, medical, allergyStatus, allergyDetails };
}

function text_(value, maxLength) {
  const result = typeof value === 'string' ? value.trim() : '';
  if (result.length > maxLength) throw new Error('One of the fields is too long.');
  return result;
}

function registerValues_(child) {
  return [child.id, literal_(child.name), literal_(child.dob), child.age,
    literal_(child.guardian), literal_(child.contact), literal_(child.medical), child.archived,
    literal_(child.allergyStatus), literal_(child.allergyDetails)];
}

function literal_(value) {
  // Force user-entered fields to stay text, including leading zeroes and formula-like names.
  return value ? "'" + value : '';
}

function validBirthDate_(dob, day) {
  if (typeof dob !== 'string' || !/^\d{4}-\d{2}-\d{2}$/.test(dob) || dob > day) return false;
  const birthday = new Date(dob + 'T00:00:00Z');
  return !isNaN(birthday.getTime()) && birthday.toISOString().slice(0, 10) === dob;
}

function dateKey_(value) {
  if (value instanceof Date) return Utilities.formatDate(value, TIME_ZONE, 'yyyy-MM-dd');
  const text = String(value || '').trim();
  const match = text.match(/^(\d{1,2})[-/](\d{1,2}|[a-z]{3})[-/](\d{4})$/i);
  if (!match) return text;
  const months = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
  const month = /^\d+$/.test(match[2]) ? Number(match[2]) : months.indexOf(match[2].toLowerCase()) + 1;
  const iso = match[3] + '-' + String(month).padStart(2, '0') + '-' + match[1].padStart(2, '0');
  return validBirthDate_(iso, '9999-12-31') ? iso : text;
}

function displayTime_(value) {
  return value instanceof Date ? Utilities.formatDate(value, TIME_ZONE, 'h:mm a') : String(value);
}

function requireChild_(child) {
  if (!child) throw new Error('This child is no longer in the register. Refresh attendance.');
}

// The original Attendance tab is a child-by-Sunday grid, starting dates in F.
const MATRIX_HEADERS = ['Name', 'Surname', 'Age', 'Parent / Guardian', 'Contact'];
const MATRIX_CHILD_MARKER = '\n[KIDS_CHURCH_CHILD_ID]';
const MATRIX_VISIT_MARKER = '\n[KIDS_CHURCH_ATTENDANCE]';

function matrixNoteData_(note, marker) {
  const index = note.lastIndexOf(marker);
  if (index < 0) return null;
  try { return JSON.parse(note.slice(index + marker.length)); }
  catch (error) { throw new Error('An attendance cell note is damaged. Please ask a leader to check it.'); }
}

function setMatrixNote_(cell, marker, data) {
  const note = cell.getNote();
  const index = note.lastIndexOf(marker);
  cell.setNote((index < 0 ? note : note.slice(0, index)) + marker + JSON.stringify(data));
}

function matrixDateColumn_(sheet, day, create) {
  const last = sheet.getLastColumn();
  const headings = last > 5 ? sheet.getRange(1, 6, 1, last - 5).getValues()[0] : [];
  const matches = headings.map((value, index) => dateKey_(value) === day ? index + 6 : 0).filter(Boolean);
  if (matches.length > 1) throw new Error('There are duplicate date columns in Attendance. Ask a leader to check them.');
  if (matches.length) {
    if (create) formatMatrixDateColumn_(sheet, matches[0]);
    return matches[0];
  }
  if (!create) return 0;
  const column = Math.max(6, last + 1);
  if (column > sheet.getMaxColumns()) sheet.insertColumnsAfter(sheet.getMaxColumns(), column - sheet.getMaxColumns());
  const display = day.slice(8, 10) + '/' + day.slice(5, 7) + '/' + day.slice(0, 4);
  sheet.getRange(1, column).setValue(literal_(display));
  formatMatrixDateColumn_(sheet, column);
  return column;
}

function matrixRows_(sheet) {
  return sheet.getLastRow() < 2 ? [] : sheet.getRange(2, 1, sheet.getLastRow() - 1, 5).getValues();
}

function matrixRowChild_(values, children) {
  const name = normaliseName_(String(values[0]) + ' ' + String(values[1]));
  const contact = normaliseContact_(String(values[4]));
  const guardian = normaliseName_(String(values[3]));
  const matches = children.filter(child => normaliseName_(child.name) === name &&
    ((contact && normaliseContact_(child.contact) === contact) ||
     (guardian && normaliseName_(child.guardian) === guardian)));
  if (matches.length > 1) throw new Error('Attendance has an ambiguous child name. Please ask a leader to check the register.');
  return matches[0];
}

function readMatrixDay_(sheet, day) {
  const column = matrixDateColumn_(sheet, day, false);
  const rows = matrixRows_(sheet);
  if (!column || !rows.length) return [];
  const register = openTab_(sheet.getParent(), 'Kids Church Register', REGISTER_HEADERS);
  const children = readRegister_(register);
  const values = sheet.getRange(2, column, rows.length, 1).getValues();
  const notes = sheet.getRange(2, column, rows.length, 1).getNotes();
  const bindings = sheet.getRange(2, 1, rows.length, 1).getNotes();
  const visits = [];
  rows.forEach((row, index) => {
    if (String(values[index][0]).trim().toLowerCase() !== 'yes') return;
    const saved = matrixNoteData_(notes[index][0], MATRIX_VISIT_MARKER);
    const binding = matrixNoteData_(bindings[index][0], MATRIX_CHILD_MARKER);
    const id = saved ? saved.childId : binding;
    const child = id ? children.find(child => child.id === id) : matrixRowChild_(row, children);
    if (!child) throw new Error('A marked attendance row does not match the register. Ask a leader to check it.');
    if (saved && saved.day !== day) throw new Error('An attendance note has the wrong service date. Ask a leader to check it.');
    if (visits.some(visit => visit.registryId === child.id)) throw new Error('A child has duplicate attendance rows. Ask a leader to check them.');
    visits.push({ row: index + 2, column, registryId: child.id, name: child.name,
      timeIn: saved && saved.timeIn ? displayTime_(new Date(saved.timeIn)) : '',
      timeOut: saved && saved.timeOut ? displayTime_(new Date(saved.timeOut)) : '',
      out: !!(saved && saved.timeOut) });
  });
  return visits;
}

function signInMatrix_(sheet, today, child, day, now) {
  const priorVisit = today.find(visit => visit.registryId === child.id);
  if (priorVisit) {
    if (priorVisit.out) throw new Error('This child has already signed out today.');
    return;
  }
  const rows = matrixRows_(sheet);
  const bindings = rows.length ? sheet.getRange(2, 1, rows.length, 1).getNotes() : [];
  const registerChildren = readRegister_(openTab_(sheet.getParent(), 'Kids Church Register', REGISTER_HEADERS));
  const matches = [];
  rows.forEach((values, index) => {
    const bound = matrixNoteData_(bindings[index][0], MATRIX_CHILD_MARKER);
    if (bound ? bound === child.id : (matrixRowChild_(values, registerChildren) || {}).id === child.id) matches.push(index + 2);
  });
  if (matches.length > 1) throw new Error('A child has duplicate attendance rows. Ask a leader to check them.');
  let row = matches[0];
  if (!row) {
    row = sheet.getLastRow() + 1;
    if (row > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), row - sheet.getMaxRows());
    const parts = child.name.trim().split(/\s+/);
    const first = parts.shift();
    sheet.getRange(row, 1, 1, 5).setValues([[literal_(first), literal_(parts.join(' ')), child.age,
      literal_(child.guardian), literal_(child.contact)]]);
  }
  setMatrixNote_(sheet.getRange(row, 1), MATRIX_CHILD_MARKER, child.id);
  const column = matrixDateColumn_(sheet, day, true);
  const cell = sheet.getRange(row, column);
  const saved = matrixNoteData_(cell.getNote(), MATRIX_VISIT_MARKER);
  if (saved && (saved.childId !== child.id || saved.day !== day)) throw new Error('Attendance note does not match this child and date. Ask a leader to check it.');
  if (saved && saved.timeOut) throw new Error('This child has already signed out today.');
  const value = String(cell.getValue()).trim().toLowerCase();
  if (value && value !== 'yes') throw new Error('This attendance cell already contains another value. Please ask a leader to check it.');
  // Save metadata first so a retry after a partial write retains the original time.
  setMatrixNote_(cell, MATRIX_VISIT_MARKER, saved || { childId: child.id, day, timeIn: now.toISOString(), timeOut: '' });
  cell.setValue('Yes');
  formatMatrixYes_(cell);
}

function signOutVisit_(attendance, visit, day, now) {
  if (visit.out) return;
  if (!attendance.matrixSheet) {
    attendance.getRange(visit.row, 5).setValue(now).setNumberFormat('hh:mm am/pm');
    return;
  }
  const cell = attendance.matrixSheet.getRange(visit.row, visit.column);
  const saved = matrixNoteData_(cell.getNote(), MATRIX_VISIT_MARKER) ||
    { childId: visit.registryId, day, timeIn: '', timeOut: '' };
  if (saved.childId !== visit.registryId || saved.day !== day) throw new Error('Attendance note does not match this child and date.');
  if (!saved.timeOut) {
    saved.timeOut = now.toISOString();
    setMatrixNote_(cell, MATRIX_VISIT_MARKER, saved);
  }
}

// Copy formats only: attendance values and timestamp notes must stay untouched.
function formatMatrixDateColumn_(sheet, column) {
  const rows = sheet.getMaxRows();
  if (column > 6) {
    sheet.getRange(1, 6, rows, 1).copyFormatToRange(sheet, column, column, 1, rows);
    sheet.setColumnWidth(column, sheet.getColumnWidth(6));
  } else {
    sheet.getRange(1, column).setBackground('#2563eb').setFontColor('#ffffff')
      .setFontWeight('bold').setHorizontalAlignment('center');
  }
  // Alternating row colours belong to a banded range, which must include new columns/rows.
  sheet.getBandings().forEach(banding => {
    const range = banding.getRange();
    if (range.getColumn() > 6 || range.getLastColumn() < 6) return;
    const lastColumn = Math.max(range.getLastColumn(), column);
    const lastRow = Math.max(range.getLastRow(), sheet.getLastRow());
    if (lastColumn !== range.getLastColumn() || lastRow !== range.getLastRow()) {
      banding.setRange(sheet.getRange(range.getRow(), range.getColumn(),
        lastRow - range.getRow() + 1, lastColumn - range.getColumn() + 1));
    }
  });
  if (sheet.getLastRow() > 1) {
    const values = sheet.getRange(2, column, sheet.getLastRow() - 1, 1).getValues();
    values.forEach((row, index) => {
      if (String(row[0]).trim().toLowerCase() === 'yes') formatMatrixYes_(sheet.getRange(index + 2, column));
    });
  }
}

function formatMatrixYes_(cell) {
  cell.setFontColor('#188038').setFontWeight('bold').setHorizontalAlignment('center');
}
