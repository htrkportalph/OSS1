// ================================
// HTRK MEMBER REGISTRATION ONLY
// Standalone Apps Script server for Form A registration.
// ================================

const FORM_ID = '1X0A1WvMFktspt6MK4gyw3RQKyvNbH41yxGRyLyPKEMY';
const SETTINGS_ID = '1kQfNFHz18nsHq0P9oNxqc8QdQcVRPbYjLc3x5JUO5gA';
const SETTINGS_SHEET = 'Credentials';
const FORM_A = 'Form A';
const FORM_B = 'Form B';
const FORM_C_EXIT = 'Form C : Exit Form';

const FORM_B_STATUS_COL = 10;
const FORM_B_REASON_COL = 11;
const FORM_B_MATCH_COL = 12;
const FORM_A_UNICODE_COL = 1;
const FORM_A_TIMESTAMP_COL = 2;
const FORM_A_EMAIL_COL = 3;
const FORM_A_FIRST_NAME_COL = 4;
const FORM_A_MIDDLE_INITIAL_COL = 5;
const FORM_A_LAST_NAME_COL = 6;
const FORM_A_FB_NAME_COL = 7;
const FORM_A_CODE_NAME_COL = 8;
const FORM_A_LOCATION_COL = 9;
const FORM_A_MOBILE_COL = 10;
const FORM_A_BIRTHDATE_COL = 12;
const FORM_A_FB_LINK_COL = 13;
const FORM_A_SOURCE_COL = 14;
const FORM_A_SOURCE_DETAIL_COL = 15;
const FORM_A_AGE_COL = 16;
const FORM_A_STATUS_COL = 17;

const REGISTRATION_OTP_TTL_SECONDS = 10 * 60;
const REGISTRATION_OTP_RESEND_SECONDS = 60;
const PSGC_API_BASE_URL = 'https://psgc.cloud/api';
const PSGC_LOCATION_CACHE_SECONDS = 12 * 60 * 60;
const PSGC_NCR_REGION_CODE = '1300000000';
const PSGC_NCR_PROVINCE_CODE = '__NCR__';
const PSGC_NCR_PROVINCE_NAME = 'Metro Manila';
const FACEBOOK_LINK_GUIDE_PRESENTATION_ID = '1JQY81PA9PVyyALMnKEoA15DLNV_MWrFSkLS5pefOTUY';
const FACEBOOK_LINK_GUIDE_PRESENTATION_URL = 'https://docs.google.com/presentation/d/1JQY81PA9PVyyALMnKEoA15DLNV_MWrFSkLS5pefOTUY/edit?usp=drive_link';

const UNICODE_REGEX = /^[A-Za-z][0-9]{2}[A-Za-z]{2}[0-9]{3}$/;
const EMAIL_REGEX = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
const URL_REGEX = /^https?:\/\/.+/i;
const PHONE_REGEX = /^\d+$/;

const PSGC_REGION_CODES_BY_NAME = {
  'region i': '0100000000',
  'region i ilocos region': '0100000000',
  'region i (ilocos region)': '0100000000',
  'region ii': '0200000000',
  'region ii cagayan valley': '0200000000',
  'region ii (cagayan valley)': '0200000000',
  'region iii': '0300000000',
  'region iii central luzon': '0300000000',
  'region iii (central luzon)': '0300000000',
  'region iv-a': '0400000000',
  'region iv-a calabarzon': '0400000000',
  'region iv-a (calabarzon)': '0400000000',
  'region iv-b': '1700000000',
  'mimaropa': '1700000000',
  'mimaropa region': '1700000000',
  'region v': '0500000000',
  'region v bicol region': '0500000000',
  'region v (bicol region)': '0500000000',
  'region vi': '0600000000',
  'region vi western visayas': '0600000000',
  'region vi (western visayas)': '0600000000',
  'region vii': '0700000000',
  'region vii central visayas': '0700000000',
  'region vii (central visayas)': '0700000000',
  'region viii': '0800000000',
  'region viii eastern visayas': '0800000000',
  'region viii (eastern visayas)': '0800000000',
  'region ix': '0900000000',
  'region ix zamboanga peninsula': '0900000000',
  'region ix (zamboanga peninsula)': '0900000000',
  'region x': '1000000000',
  'region x northern mindanao': '1000000000',
  'region x (northern mindanao)': '1000000000',
  'region xi': '1100000000',
  'region xi davao region': '1100000000',
  'region xi (davao region)': '1100000000',
  'region xii': '1200000000',
  'region xii soccsksargen': '1200000000',
  'region xii (soccsksargen)': '1200000000',
  'ncr': PSGC_NCR_REGION_CODE,
  'national capital region': PSGC_NCR_REGION_CODE,
  'national capital region ncr': PSGC_NCR_REGION_CODE,
  'national capital region (ncr)': PSGC_NCR_REGION_CODE,
  'metro manila': PSGC_NCR_REGION_CODE,
  'car': '1400000000',
  'cordillera administrative region': '1400000000',
  'cordillera administrative region car': '1400000000',
  'cordillera administrative region (car)': '1400000000',
  'barmm': '1900000000',
  'bangsamoro autonomous region in muslim mindanao': '1900000000',
  'caraga': '1600000000'
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('HTRK Portal - Member Registration')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function openSpreadsheet_(id) {
  try {
    return SpreadsheetApp.openById(id);
  } catch (err) {
    throw new Error('Unable to open spreadsheet. Please check the spreadsheet ID and script permissions.');
  }
}

function getFormSheet_(sheetName) {
  const sh = openSpreadsheet_(FORM_ID).getSheetByName(sheetName);
  if (!sh) throw new Error(sheetName + ' sheet not found.');
  return sh;
}

function normalize_(value) {
  return String(value || '').trim().toLowerCase();
}

function normalizeUpper_(value) {
  return String(value || '').trim().toUpperCase();
}

function findHeaderIndex_(headers, names, fallbackIndex) {
  const lookup = {};
  (headers || []).forEach(function (header, index) {
    const key = normalize_(header);
    if (key && !Object.prototype.hasOwnProperty.call(lookup, key)) lookup[key] = index;
  });

  for (let i = 0; i < names.length; i++) {
    const key = normalize_(names[i]);
    if (Object.prototype.hasOwnProperty.call(lookup, key)) return lookup[key];
  }

  return fallbackIndex;
}

function validateEmail_(value, fieldName) {
  if (!EMAIL_REGEX.test(String(value || '').trim())) {
    throw new Error(fieldName + ' must be a valid email address.');
  }
}

function validateUrl_(value, fieldName) {
  if (!URL_REGEX.test(String(value || '').trim())) {
    throw new Error(fieldName + ' must be a valid web link starting with http:// or https://');
  }
}

function validatePhone_(value, fieldName) {
  if (!PHONE_REGEX.test(String(value || '').trim())) {
    throw new Error(fieldName + ' must contain numbers only.');
  }
}

function validateUnicode_(value, fieldName) {
  if (!UNICODE_REGEX.test(String(value || '').trim())) {
    throw new Error(fieldName + ' must follow format like H25JB001');
  }
}

function cleanRegistrationLocationPart_(value) {
  return String(value || '').trim().replace(/\s+/g, ' ');
}

function normalizeRegistrationLocation_(data) {
  const source = data || {};
  const region = cleanRegistrationLocationPart_(source.region || source.locationRegion || source.regRegion);
  const province = cleanRegistrationLocationPart_(source.province || source.locationProvince || source.regProvince);
  const city = cleanRegistrationLocationPart_(source.city || source.locationCity || source.regCity);
  const rawLocation = cleanRegistrationLocationPart_(source.location);
  let parts = [];

  if (region && province && city) return [region, province, city].join(' | ');

  parts = rawLocation.indexOf('|') !== -1
    ? rawLocation.split(/\s*\|\s*/)
    : rawLocation.split(/\s+-\s+/);

  parts = parts.map(cleanRegistrationLocationPart_);
  return parts.length === 3 ? parts.join(' | ') : rawLocation;
}

function validateRegistrationLocation_(location) {
  const parts = String(location || '').split(' | ').map(cleanRegistrationLocationPart_);
  if (parts.length !== 3 || !parts[0] || !parts[1] || !parts[2]) {
    throw new Error('Please choose Region, Province, and City for Location.');
  }
}

function formatBirthdate_(value) {
  const parts = String(value || '').trim().split('-');
  if (parts.length !== 3) throw new Error('Birthday is invalid.');

  const year = Number(parts[0]);
  const month = Number(parts[1]);
  const day = Number(parts[2]);
  const date = new Date(year, month - 1, day);

  if (!year || !month || !day || date.getFullYear() !== year || date.getMonth() !== month - 1 || date.getDate() !== day) {
    throw new Error('Birthday is invalid.');
  }

  const today = new Date();
  let age = today.getFullYear() - date.getFullYear();
  const birthdayThisYear = new Date(today.getFullYear(), date.getMonth(), date.getDate());
  if (today < birthdayThisYear) age--;
  if (age <= 17 || age >= 60) throw new Error('Birthday is invalid.');

  return String(month).padStart(2, '0') + '/' + String(day).padStart(2, '0') + '/' + year;
}

function getSortTime_(value, displayValue, rowNumber) {
  if (value instanceof Date && !isNaN(value.getTime())) return value.getTime();
  const parsed = Date.parse(String(displayValue || value || '').trim());
  return !isNaN(parsed) ? parsed : Number(rowNumber) || 0;
}

function normalizeUrl_(value) {
  const url = String(value || '').trim();
  if (!url) return '';
  if (/^https?:\/\//i.test(url)) return url;
  return 'https://' + url.replace(/^\/+/, '');
}

function normalizeUrlKey_(value) {
  return normalizeUrl_(value).toLowerCase().replace(/\/+$/, '');
}

function getCredentialRecordByEmail_(email) {
  const inputEmail = normalize_(email);
  let sh;
  let values;

  if (!inputEmail) return null;

  try {
    sh = openSpreadsheet_(SETTINGS_ID).getSheetByName(SETTINGS_SHEET);
  } catch (err) {
    return null;
  }
  if (!sh || sh.getLastRow() < 2) return null;

  values = sh.getRange(2, 1, sh.getLastRow() - 1, Math.max(9, sh.getLastColumn())).getDisplayValues();
  for (let i = 0; i < values.length; i++) {
    if (normalize_(values[i][1]) === inputEmail) {
      return {
        unicode: normalizeUpper_(values[i][0]),
        email: normalize_(values[i][1]),
        status: String(values[i][5] || '').trim(),
        role: String(values[i][6] || '').trim(),
        department: String(values[i][7] || '').trim(),
        team: String(values[i][8] || '').trim()
      };
    }
  }
  return null;
}

function getCredentialRecordByUnicode_(unicode) {
  const inputUnicode = normalizeUpper_(unicode);
  let sh;
  let values;

  if (!inputUnicode) return null;

  try {
    sh = openSpreadsheet_(SETTINGS_ID).getSheetByName(SETTINGS_SHEET);
  } catch (err) {
    return null;
  }
  if (!sh || sh.getLastRow() < 2) return null;

  values = sh.getRange(2, 1, sh.getLastRow() - 1, Math.max(9, sh.getLastColumn())).getDisplayValues();
  for (let i = 0; i < values.length; i++) {
    if (normalizeUpper_(values[i][0]) === inputUnicode) {
      return {
        unicode: inputUnicode,
        email: normalize_(values[i][1]),
        status: String(values[i][5] || '').trim(),
        role: String(values[i][6] || '').trim(),
        department: String(values[i][7] || '').trim(),
        team: String(values[i][8] || '').trim()
      };
    }
  }
  return null;
}

function getRecruitmentApprovalColumns_(values) {
  const headers = (values && values.length) ? (values[0] || []).map(normalize_) : [];
  return {
    timestampCol: findHeaderIndex_(headers, ['timestamp', 'time stamp'], 0),
    unicodeCol: findHeaderIndex_(headers, ['unicode of member', 'unicode member', 'unicode'], 2),
    statusCol: findHeaderIndex_(headers, ['status'], FORM_B_STATUS_COL - 1),
    reasonCol: findHeaderIndex_(headers, ['reason', 'rejection reason'], FORM_B_REASON_COL - 1),
    matchCol: findHeaderIndex_(headers, ['match'], FORM_B_MATCH_COL - 1)
  };
}

function getLatestFormBStatusByUnicode_(unicode) {
  const normalizedUnicode = normalizeUpper_(unicode);
  const sh = getFormSheet_(FORM_B);
  const lastRow = sh.getLastRow();
  const lastCol = Math.max(sh.getLastColumn(), FORM_B_MATCH_COL);
  let latestStatus = '';

  if (!normalizedUnicode || lastRow < 2) return latestStatus;

  const values = sh.getRange(1, 1, lastRow, lastCol).getValues();
  const cols = getRecruitmentApprovalColumns_(values);

  for (let i = 1; i < values.length; i++) {
    if (normalizeUpper_(values[i][cols.unicodeCol]) === normalizedUnicode) {
      latestStatus = String(values[i][cols.statusCol] || '').trim();
    }
  }

  return latestStatus;
}

function getLatestApprovedFormBTimeByUnicode_(unicode) {
  const normalizedUnicode = normalizeUpper_(unicode);
  const sh = getFormSheet_(FORM_B);
  const lastRow = sh.getLastRow();
  const lastCol = Math.max(sh.getLastColumn(), FORM_B_MATCH_COL);
  let latest = null;

  if (!normalizedUnicode || lastRow < 2) return latest;

  const values = sh.getRange(1, 1, lastRow, lastCol).getValues();
  const displayValues = sh.getRange(1, 1, lastRow, lastCol).getDisplayValues();
  const cols = getRecruitmentApprovalColumns_(values);

  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const display = displayValues[i] || row;
    const rowUnicode = normalizeUpper_(display[cols.unicodeCol] || row[cols.unicodeCol]);
    const status = normalize_(display[cols.statusCol] || row[cols.statusCol]);
    const sortTime = getSortTime_(row[cols.timestampCol], display[cols.timestampCol], i + 1);
    if (rowUnicode !== normalizedUnicode || status !== 'approved') continue;
    if (!latest || sortTime >= latest.sortTime) latest = { row: i + 1, status: status, sortTime: sortTime };
  }

  return latest;
}

function getLatestApprovedExitTimeByUnicode_(unicode) {
  const normalizedUnicode = normalizeUpper_(unicode);
  let sh;
  let latest = null;

  if (!normalizedUnicode) return latest;

  try {
    sh = getFormSheet_(FORM_C_EXIT);
  } catch (err) {
    return latest;
  }
  if (sh.getLastRow() < 2) return latest;

  const values = sh.getRange(1, 1, sh.getLastRow(), Math.max(10, sh.getLastColumn())).getValues();
  const displayValues = sh.getRange(1, 1, sh.getLastRow(), Math.max(10, sh.getLastColumn())).getDisplayValues();
  const headers = (values[0] || []).map(normalize_);
  const unicodeCol = findHeaderIndex_(headers, ['unicode of member', 'unicode member', 'unicode'], 3);
  const statusCol = findHeaderIndex_(headers, ['status'], 9);
  const effectiveDateCol = findHeaderIndex_(headers, ['effective date'], 5);
  const processedAtCol = findHeaderIndex_(headers, ['processed at', 'processed timestamp'], 17);
  const timestampCol = findHeaderIndex_(headers, ['timestamp'], 0);

  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const display = displayValues[i] || row;
    const rowUnicode = normalizeUpper_(display[unicodeCol] || row[unicodeCol]);
    const status = String(display[statusCol] || row[statusCol] || '').trim();
    const sortTime = getSortTime_(
      row[effectiveDateCol] || row[processedAtCol] || row[timestampCol],
      display[effectiveDateCol] || display[processedAtCol] || display[timestampCol],
      i + 1
    );
    if (rowUnicode !== normalizedUnicode || normalize_(status) !== 'approved') continue;
    if (!latest || sortTime >= latest.sortTime) latest = { row: i + 1, status: 'Approved', sortTime: sortTime };
  }

  return latest;
}

function getCurrentMemberLifecycleStatusByUnicode_(unicode) {
  const normalizedUnicode = normalizeUpper_(unicode);
  if (!normalizedUnicode) return '';

  const latestApprovedRecruitment = getLatestApprovedFormBTimeByUnicode_(normalizedUnicode);
  const latestApprovedExit = getLatestApprovedExitTimeByUnicode_(normalizedUnicode);

  if (latestApprovedExit && (!latestApprovedRecruitment || latestApprovedExit.sortTime >= latestApprovedRecruitment.sortTime)) return 'Inactive';
  if (latestApprovedRecruitment) return 'Active';
  return '';
}

function isInactiveMemberStatus_(status) {
  const value = normalize_(status);
  return value === 'inactive' || value === 'deactivated' || value === 'disabled' || value === 'terminated';
}

function isActiveMemberStatus_(status) {
  const value = normalize_(status);
  return value === 'approved' || value === 'active';
}

function isRejectedMemberStatus_(status) {
  return normalize_(status) === 'rejected';
}

function isOpenRegistrationStatus_(status) {
  const value = normalize_(status);
  if (!value) return false;
  if (value === 'pending' || value === 'returned' || value === 'under review' || value === 'for approval') return true;
  return value.indexOf('pending') === 0;
}

function buildFormARegistrationRecord_(row, display, rowNumber) {
  const unicode = normalizeUpper_(display[FORM_A_UNICODE_COL - 1] || row[FORM_A_UNICODE_COL - 1]);
  const rowEmail = normalize_(row[FORM_A_EMAIL_COL - 1] || display[FORM_A_EMAIL_COL - 1]);
  const fbName = String(display[FORM_A_FB_NAME_COL - 1] || row[FORM_A_FB_NAME_COL - 1] || '').trim();
  const fbLink = normalizeUrl_(display[FORM_A_FB_LINK_COL - 1] || row[FORM_A_FB_LINK_COL - 1]);
  const formAStatus = String(display[FORM_A_STATUS_COL - 1] || row[FORM_A_STATUS_COL - 1] || '').trim();
  const formBStatus = getLatestFormBStatusByUnicode_(unicode);
  const lifecycleStatus = getCurrentMemberLifecycleStatusByUnicode_(unicode);
  const credentialRecord = (unicode ? getCredentialRecordByUnicode_(unicode) : null) || getCredentialRecordByEmail_(rowEmail) || {};
  const credentialStatus = String(credentialRecord.status || '').trim();
  const record = {
    row: rowNumber,
    unicode: unicode,
    email: rowEmail,
    fbName: fbName,
    fbNameKey: normalize_(fbName),
    fbLink: fbLink,
    fbLinkKey: normalizeUrlKey_(fbLink),
    status: formAStatus,
    formBStatus: formBStatus,
    lifecycleStatus: lifecycleStatus,
    credentialStatus: credentialStatus,
    reusable: isRejectedMemberStatus_(formAStatus) || isRejectedMemberStatus_(formBStatus)
  };

  record.inactiveMember = lifecycleStatus === 'Inactive' || isInactiveMemberStatus_(credentialStatus) || isInactiveMemberStatus_(formAStatus);
  record.activeMember = !record.inactiveMember && !record.reusable && (lifecycleStatus === 'Active' || isActiveMemberStatus_(credentialStatus) || isActiveMemberStatus_(formAStatus) || isActiveMemberStatus_(formBStatus));
  record.pendingOrReview = !record.reusable && !record.activeMember && (isOpenRegistrationStatus_(formAStatus) || isOpenRegistrationStatus_(formBStatus));
  return record;
}

function getFormARegistrationRecordsByMatcher_(matcher) {
  const sh = getFormSheet_(FORM_A);
  const lastRow = sh.getLastRow();
  const lastCol = Math.max(sh.getLastColumn(), FORM_A_STATUS_COL);
  const records = [];

  if (typeof matcher !== 'function' || lastRow < 2) return records;

  const values = sh.getRange(2, 1, lastRow - 1, lastCol).getValues();
  const displayValues = sh.getRange(2, 1, lastRow - 1, lastCol).getDisplayValues();

  for (let i = 0; i < values.length; i++) {
    const record = buildFormARegistrationRecord_(values[i], displayValues[i], i + 2);
    if (matcher(record)) records.push(record);
  }

  return records;
}

function buildFastFormAEmailRecord_(row, display, rowNumber) {
  const unicode = normalizeUpper_(display[FORM_A_UNICODE_COL - 1] || row[FORM_A_UNICODE_COL - 1]);
  const rowEmail = normalize_(row[FORM_A_EMAIL_COL - 1] || display[FORM_A_EMAIL_COL - 1]);
  const fbName = String(display[FORM_A_FB_NAME_COL - 1] || row[FORM_A_FB_NAME_COL - 1] || '').trim();
  const fbLink = normalizeUrl_(display[FORM_A_FB_LINK_COL - 1] || row[FORM_A_FB_LINK_COL - 1]);
  const formAStatus = String(display[FORM_A_STATUS_COL - 1] || row[FORM_A_STATUS_COL - 1] || '').trim();
  const record = {
    row: rowNumber,
    unicode: unicode,
    email: rowEmail,
    fbName: fbName,
    fbNameKey: normalize_(fbName),
    fbLink: fbLink,
    fbLinkKey: normalizeUrlKey_(fbLink),
    status: formAStatus,
    formBStatus: '',
    lifecycleStatus: '',
    credentialStatus: '',
    reusable: false,
    inactiveMember: false,
    activeMember: false,
    pendingOrReview: false
  };

  if (isRejectedMemberStatus_(formAStatus)) {
    record.reusable = true;
    return record;
  }

  if (isInactiveMemberStatus_(formAStatus)) {
    record.inactiveMember = true;
    return record;
  }

  if (isActiveMemberStatus_(formAStatus)) {
    record.activeMember = true;
    return record;
  }

  if (isOpenRegistrationStatus_(formAStatus)) {
    record.pendingOrReview = true;
    return record;
  }

  return buildFormARegistrationRecord_(row, display, rowNumber);
}

function getFormAEmailRecords_(email) {
  const inputEmail = normalize_(email);
  const sh = getFormSheet_(FORM_A);
  const lastRow = sh.getLastRow();
  const lastCol = Math.max(sh.getLastColumn(), FORM_A_STATUS_COL);
  const records = [];
  let emailValues;

  if (!inputEmail || lastRow < 2) return records;

  emailValues = sh.getRange(2, FORM_A_EMAIL_COL, lastRow - 1, 1).getDisplayValues();

  for (let i = 0; i < emailValues.length; i++) {
    if (normalize_(emailValues[i][0]) !== inputEmail) continue;

    const rowNumber = i + 2;
    const row = sh.getRange(rowNumber, 1, 1, lastCol).getValues()[0];
    const display = sh.getRange(rowNumber, 1, 1, lastCol).getDisplayValues()[0];
    records.push(buildFastFormAEmailRecord_(row, display, rowNumber));
  }

  return records;
}

function getFormAFbLinkRecords_(fbLink) {
  const inputLink = normalizeUrlKey_(fbLink);
  const sh = getFormSheet_(FORM_A);
  const lastRow = sh.getLastRow();
  const lastCol = Math.max(sh.getLastColumn(), FORM_A_STATUS_COL);
  const records = [];
  let linkValues;

  if (!inputLink || lastRow < 2) return records;

  linkValues = sh.getRange(2, FORM_A_FB_LINK_COL, lastRow - 1, 1).getDisplayValues();

  for (let i = 0; i < linkValues.length; i++) {
    if (normalizeUrlKey_(linkValues[i][0]) !== inputLink) continue;

    const rowNumber = i + 2;
    const row = sh.getRange(rowNumber, 1, 1, lastCol).getValues()[0];
    const display = sh.getRange(rowNumber, 1, 1, lastCol).getDisplayValues()[0];
    records.push(buildFastFormAEmailRecord_(row, display, rowNumber));
  }

  return records;
}

function getFormAFbNameRecords_(fbName) {
  const inputName = normalize_(fbName);
  const sh = getFormSheet_(FORM_A);
  const lastRow = sh.getLastRow();
  const lastCol = Math.max(sh.getLastColumn(), FORM_A_STATUS_COL);
  const records = [];
  let nameValues;

  if (!inputName || lastRow < 2) return records;

  nameValues = sh.getRange(2, FORM_A_FB_NAME_COL, lastRow - 1, 1).getDisplayValues();

  for (let i = 0; i < nameValues.length; i++) {
    if (normalize_(nameValues[i][0]) !== inputName) continue;

    const rowNumber = i + 2;
    const row = sh.getRange(rowNumber, 1, 1, lastCol).getValues()[0];
    const display = sh.getRange(rowNumber, 1, 1, lastCol).getDisplayValues()[0];
    records.push(buildFastFormAEmailRecord_(row, display, rowNumber));
  }

  return records;
}

function getBlockingFormARegistrationRecord_(records) {
  const list = records || [];
  for (let i = 0; i < list.length; i++) if (list[i].activeMember) return list[i];
  for (let i = 0; i < list.length; i++) if (list[i].pendingOrReview) return list[i];
  return null;
}

function getLatestReusableFormARegistrationRecord_(records) {
  let latest = null;
  (records || []).forEach(function (record) {
    if (!record || (!record.reusable && !record.inactiveMember)) return;
    if (!latest || Number(record.row || 0) >= Number(latest.row || 0)) latest = record;
  });
  return latest;
}

function assertNoBlockingFormARegistrationRecords_(records, fieldLabel) {
  const blockingRecord = getBlockingFormARegistrationRecord_(records);
  if (!blockingRecord) return;
  if (blockingRecord.activeMember) {
    if (fieldLabel === 'Email address') {
      throw new Error('Email address is already registered to an active member.');
    }
    throw new Error(fieldLabel + ' is already used by an active member. Active members cannot register again using the same ' + fieldLabel.toLowerCase() + '.');
  }
  if (fieldLabel === 'Email address') {
    throw new Error('Email address is already registered and is still pending or under review.');
  }
  throw new Error(fieldLabel + ' is already registered and is still pending or under review. Contact any recruitment admin for assistance.');
}

function getReusableFormAEmailRecord_(email) {
  const records = getFormAEmailRecords_(email);
  assertNoBlockingFormARegistrationRecords_(records, 'Email address');
  return getLatestReusableFormARegistrationRecord_(records);
}

function getReusableFormARegistrationRecord_(email, fbLink, fbName) {
  const groups = [
    { field: 'Email address', records: getFormAEmailRecords_(email) },
    { field: 'FB Link', records: getFormAFbLinkRecords_(fbLink) },
    { field: 'Facebook name', records: getFormAFbNameRecords_(fbName) }
  ];
  const reusableRecords = [];
  const seenRows = {};
  let selected = null;

  groups.forEach(function (group) {
    const reusable = getLatestReusableFormARegistrationRecord_(group.records);
    assertNoBlockingFormARegistrationRecords_(group.records, group.field);
    if (reusable && !seenRows[reusable.row]) {
      seenRows[reusable.row] = true;
      reusableRecords.push(reusable);
    }
  });

  reusableRecords.forEach(function (record) {
    if (!selected) {
      selected = record;
      return;
    }
    if (record.unicode && selected.unicode && record.unicode !== selected.unicode) {
      throw new Error('The email address, FB Link, or Facebook name matches different inactive member records. Please contact recruitment admin to confirm the correct Unicode.');
    }
    if (Number(record.row || 0) > Number(selected.row || 0)) selected = record;
  });

  return selected;
}

function ensureFormAEmailAvailable_(email) {
  getReusableFormAEmailRecord_(email);
}

function getFormATimestampYear_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) return value.getFullYear();
  const parsed = Date.parse(String(value || '').trim());
  return !isNaN(parsed) ? new Date(parsed).getFullYear() : 0;
}

function getExistingFormAUnicodes_(sheet) {
  const seen = {};
  if (sheet.getLastRow() < 2) return seen;
  sheet.getRange(2, FORM_A_UNICODE_COL, sheet.getLastRow() - 1, 1).getDisplayValues().forEach(function (row) {
    const unicode = normalizeUpper_(row[0]);
    if (unicode) seen[unicode] = true;
  });
  return seen;
}

function getNextFormAYearlySequence_(sheet, year) {
  let count = 0;
  if (!year || sheet.getLastRow() < 2) return 1;
  sheet.getRange(2, FORM_A_TIMESTAMP_COL, sheet.getLastRow() - 1, 1).getValues().forEach(function (row) {
    if (getFormATimestampYear_(row[0]) === year) count++;
  });
  return count + 1;
}

function generateFormAUnicode_(sheet, timestampDate, firstName, lastName) {
  const year = Number(Utilities.formatDate(timestampDate, Session.getScriptTimeZone(), 'yyyy'));
  const yearSuffix = String(year).slice(-2);
  const initials = (String(firstName || '').charAt(0) + String(lastName || '').charAt(0)).toUpperCase();
  const existingUnicodes = getExistingFormAUnicodes_(sheet);
  let sequence = getNextFormAYearlySequence_(sheet, year);
  let unicode = '';

  do {
    unicode = 'H' + yearSuffix + initials + String(sequence).padStart(3, '0');
    sequence++;
  } while (existingUnicodes[unicode]);

  return unicode;
}

function copyFormulaDown_(sheet, row, col) {
  if (row <= 1) return;
  const source = sheet.getRange(row - 1, col);
  const formula = source.getFormula();
  if (formula) source.copyTo(sheet.getRange(row, col), { contentsOnly: false });
}

function getRegistrationOtpCacheKey_(email) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, normalize_(email));
  const hash = bytes.map(function (byte) {
    return ('0' + ((byte + 256) % 256).toString(16)).slice(-2);
  }).join('');
  return 'htrk_registration_otp_' + hash;
}

function getRegistrationOtpPayload_(email) {
  const raw = CacheService.getScriptCache().get(getRegistrationOtpCacheKey_(email));
  if (!raw) return null;
  try {
    return JSON.parse(raw);
  } catch (err) {
    return null;
  }
}

function verifyRegistrationOtp_(email, otp, consume) {
  const inputEmail = normalize_(email);
  const inputOtp = String(otp || '').trim();
  const payload = getRegistrationOtpPayload_(inputEmail);

  if (!inputOtp) throw new Error('Please enter the OTP sent to your email.');
  if (!payload || payload.email !== inputEmail || Number(payload.expiresAt || 0) < new Date().getTime()) {
    throw new Error('OTP expired. Please send a new OTP.');
  }
  if (String(payload.otp || '') !== inputOtp) throw new Error('Invalid OTP. Please check the code sent to your email.');
  if (consume) CacheService.getScriptCache().remove(getRegistrationOtpCacheKey_(inputEmail));
}

function sendRegistrationOtp(email) {
  const inputEmail = normalize_(email);
  if (!inputEmail) throw new Error('Please enter your email address first.');

  validateEmail_(inputEmail, 'Email Address');
  ensureFormAEmailAvailable_(inputEmail);

  const now = new Date().getTime();
  const existingPayload = getRegistrationOtpPayload_(inputEmail);
  if (existingPayload && Number(existingPayload.sentAt || 0)) {
    const waitSeconds = REGISTRATION_OTP_RESEND_SECONDS - Math.floor((now - Number(existingPayload.sentAt)) / 1000);
    if (waitSeconds > 0) throw new Error('Please wait ' + waitSeconds + ' second(s) before sending another OTP.');
  }

  const otp = String(Math.floor(Math.random() * 1000000)).padStart(6, '0');
  CacheService.getScriptCache().put(
    getRegistrationOtpCacheKey_(inputEmail),
    JSON.stringify({ email: inputEmail, otp: otp, sentAt: now, expiresAt: now + (REGISTRATION_OTP_TTL_SECONDS * 1000) }),
    REGISTRATION_OTP_TTL_SECONDS
  );

  MailApp.sendEmail({
    to: inputEmail,
    subject: 'HTRK Member Registration OTP',
    body: [
      'Dear HTRK Applicant:',
      '',
      'Your one-time password (OTP) for the Member Registration form is:',
      '',
      otp,
      '',
      'This code will expire in 10 minutes. Please do not share this code with anyone.',
      '',
      'Thank you,',
      'HTRK Portal'
    ].join('\n')
  });

  return {
    ok: true,
    cooldownSeconds: REGISTRATION_OTP_RESEND_SECONDS,
    message: 'OTP sent to ' + inputEmail + '. Please check your email and enter the code.'
  };
}

function verifyRegistrationOtp(email, otp) {
  const inputEmail = normalize_(email);
  if (!inputEmail) throw new Error('Please enter your email address first.');
  validateEmail_(inputEmail, 'Email Address');
  ensureFormAEmailAvailable_(inputEmail);
  verifyRegistrationOtp_(inputEmail, otp, false);
  return { ok: true, message: 'OTP verified. Please continue to the registration details.' };
}

function submitRegistrationForm(data) {
  if (!data) throw new Error('No form data received.');

  const emailAddress = normalize_(data.emailAddress);
  const firstName = String(data.firstName || '').trim();
  const middleInitial = String(data.middleInitial || '').trim();
  const lastName = String(data.lastName || '').trim();
  const fullFbName = String(data.fullFbName || '').trim();
  const codeName = String(data.codeName || '').trim();
  const location = normalizeRegistrationLocation_(data);
  const mobile = String(data.mobile || '').trim();
  const birthdate = String(data.birthdate || '').trim();
  const fbLink = String(data.fbLink || '').trim();
  const howFound = String(data.howFound || '').trim();
  const sourceDetail = String(data.sourceDetail || data.otherDetail || data.referredBy || '').trim();

  if (!emailAddress || !firstName || !lastName || !fullFbName || !codeName || !location || !mobile || !birthdate || !fbLink || !howFound) {
    throw new Error('Please complete all required registration fields.');
  }

  validateEmail_(emailAddress, 'Email Address');
  verifyRegistrationOtp_(emailAddress, data.registrationOtp, true);
  validateRegistrationLocation_(location);
  validatePhone_(mobile, 'Mobile Number');
  validateUrl_(fbLink, 'FB Link');

  if (!sourceDetail) throw new Error('Please answer the source detail question.');
  if (howFound === 'Referral') validateUnicode_(sourceDetail, 'Unicode of the Referrer');

  const reusableRecord = getReusableFormARegistrationRecord_(emailAddress, fbLink, fullFbName);
  const sh = getFormSheet_(FORM_A);
  const formattedBirthdate = formatBirthdate_(birthdate);
  const lock = LockService.getScriptLock();
  const timestampDate = new Date();

  lock.waitLock(30000);
  try {
    const timestamp = Utilities.formatDate(timestampDate, Session.getScriptTimeZone(), 'M/d/yyyy HH:mm:ss');

    if (reusableRecord && reusableRecord.row) {
      const existingUnicode = normalizeUpper_(reusableRecord.unicode) || generateFormAUnicode_(sh, timestampDate, firstName, lastName);
      sh.getRange(reusableRecord.row, FORM_A_UNICODE_COL).setValue(existingUnicode);
      sh.getRange(reusableRecord.row, FORM_A_TIMESTAMP_COL, 1, FORM_A_SOURCE_DETAIL_COL - FORM_A_TIMESTAMP_COL + 1).setValues([[
        timestamp,
        emailAddress,
        firstName,
        middleInitial,
        lastName,
        fullFbName,
        codeName,
        location,
        mobile,
        '',
        formattedBirthdate,
        fbLink,
        howFound,
        sourceDetail
      ]]);
      sh.getRange(reusableRecord.row, FORM_A_STATUS_COL).setValue('Pending');
      return { ok: true, message: 'Registration resubmitted successfully. Your Unicode remains ' + existingUnicode + '.' };
    }

    const unicode = generateFormAUnicode_(sh, timestampDate, firstName, lastName);
    sh.appendRow([
      unicode,
      timestamp,
      emailAddress,
      firstName,
      middleInitial,
      lastName,
      fullFbName,
      codeName,
      location,
      mobile,
      '',
      formattedBirthdate,
      fbLink,
      howFound,
      sourceDetail,
      '',
      'Pending'
    ]);
    copyFormulaDown_(sh, sh.getLastRow(), FORM_A_AGE_COL);

    return { ok: true, message: 'Registration submitted successfully. Your Unicode is ' + unicode + '.' };
  } finally {
    lock.releaseLock();
  }
}

function getPsgcCacheKey_(path) {
  return 'psgc_' + Utilities.base64EncodeWebSafe(String(path || '')).slice(0, 90);
}

function getPsgcItems_(path) {
  const requestPath = String(path || '');
  const cache = CacheService.getScriptCache();
  const cacheKey = getPsgcCacheKey_(requestPath);
  const cached = cache.get(cacheKey);
  if (cached) return JSON.parse(cached);

  const response = UrlFetchApp.fetch(PSGC_API_BASE_URL + requestPath, {
    method: 'get',
    muteHttpExceptions: true,
    followRedirects: true
  });
  if (response.getResponseCode() < 200 || response.getResponseCode() >= 300) {
    throw new Error('Unable to load location list right now. Please try again.');
  }

  const parsed = JSON.parse(response.getContentText('UTF-8'));
  const list = Array.isArray(parsed) ? parsed : (parsed.data || parsed.value || []);
  const items = list.map(function (item) {
    return {
      name: cleanRegistrationLocationPart_(item.name || item.area_name),
      code: cleanRegistrationLocationPart_(item.code || item.psgc_code),
      type: cleanRegistrationLocationPart_(item.type || item.geographic_level)
    };
  }).filter(function (item) {
    return item.name && item.code;
  });

  cache.put(cacheKey, JSON.stringify(items), PSGC_LOCATION_CACHE_SECONDS);
  return items;
}

function getPsgcLookupKey_(value) {
  return normalize_(String(value || '').replace(/[()]/g, ' ').replace(/\s+/g, ' '));
}

function resolveRegistrationRegionCode_(regionCodeOrName) {
  const value = cleanRegistrationLocationPart_(regionCodeOrName);
  const key = getPsgcLookupKey_(value);
  if (/^\d{10}$/.test(value)) return value;
  return PSGC_REGION_CODES_BY_NAME[key] || value;
}

function resolveRegistrationProvinceCode_(regionCode, provinceCodeOrName) {
  const value = cleanRegistrationLocationPart_(provinceCodeOrName);
  const key = getPsgcLookupKey_(value);
  if (!value || value === PSGC_NCR_PROVINCE_CODE || /^\d{10}$/.test(value)) return value;
  if (regionCode === PSGC_NCR_REGION_CODE && (key === 'metro manila' || key === 'ncr')) return PSGC_NCR_PROVINCE_CODE;

  const provinces = getPsgcItems_('/regions/' + encodeURIComponent(regionCode) + '/provinces');
  for (let i = 0; i < provinces.length; i++) {
    if (getPsgcLookupKey_(provinces[i].name) === key) return provinces[i].code;
  }
  return value;
}

function getRegistrationRegions() {
  return getPsgcItems_('/regions').map(function (region) {
    return { name: region.name, code: region.code };
  });
}

function getRegistrationProvinces(regionCode) {
  const code = resolveRegistrationRegionCode_(regionCode);
  if (!code) return [];

  const provinces = getPsgcItems_('/regions/' + encodeURIComponent(code) + '/provinces').map(function (province) {
    return { name: province.name, code: province.code };
  });

  if (!provinces.length && code === PSGC_NCR_REGION_CODE) {
    return [{ name: PSGC_NCR_PROVINCE_NAME, code: PSGC_NCR_PROVINCE_CODE }];
  }

  return provinces;
}

function getRegistrationCities(regionCode, provinceCode) {
  const region = resolveRegistrationRegionCode_(regionCode);
  const province = resolveRegistrationProvinceCode_(region, provinceCode);
  const path = province === PSGC_NCR_PROVINCE_CODE
    ? '/regions/' + encodeURIComponent(region) + '/cities-municipalities'
    : '/provinces/' + encodeURIComponent(province) + '/cities-municipalities';

  if (!province || (province === PSGC_NCR_PROVINCE_CODE && !region)) return [];

  return getPsgcItems_(path)
    .filter(function (city) {
      const type = normalize_(city.type);
      return !type || type === 'city' || type === 'mun';
    })
    .map(function (city) {
      return { name: city.name, code: city.code };
    });
}

function getFacebookLinkGuideSlides() {
  const presentation = Slides.Presentations.get(FACEBOOK_LINK_GUIDE_PRESENTATION_ID, {
    fields: 'title,slides(objectId)'
  });
  const slides = (presentation.slides || []).map(function (slide, index) {
    const thumbnail = Slides.Presentations.Pages.getThumbnail(
      FACEBOOK_LINK_GUIDE_PRESENTATION_ID,
      slide.objectId,
      {
        'thumbnailProperties.mimeType': 'PNG',
        'thumbnailProperties.thumbnailSize': 'LARGE'
      }
    );
    return {
      index: index + 1,
      objectId: slide.objectId,
      imageUrl: thumbnail.contentUrl,
      width: thumbnail.width || '',
      height: thumbnail.height || ''
    };
  });

  return {
    ok: true,
    title: presentation.title || 'How to get your Facebook link',
    presentationUrl: FACEBOOK_LINK_GUIDE_PRESENTATION_URL,
    slides: slides
  };
}
