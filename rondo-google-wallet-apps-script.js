/**
 * Rondo Theatre - Google Wallet MVP
 * Version: 0.2.1
 *
 * Bind this script to the membership spreadsheet.
 * Then add the required Script Properties described in the companion guide.
 */

const SHEET_MEMBERS = 'Members';
const SHEET_LOG = 'Card Log';
const SHEET_CONFIG = 'Config';

const MEMBERS_COLUMNS = {
  firstName: 1,
  lastName: 2,
  membershipClass: 3,
  mobilePhone: 4,
  homePhone: 5,
  email: 6,
  amountPaid: 7,
  paymentDate: 8,
  expiryDate: 9,
  paymentMethod: 10,
  yearJoined: 11,
  memberId: 12,
  membershipYear: 13,
  status: 14,
  yearColour: 15,
  walletObjectId: 16,
  walletLink: 17,
  cardState: 18,
  lastGeneratedAt: 19,
  lastError: 20,
  notes: 21,
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Rondo Cards')
    .addItem('Generate card for selected row', 'generateCardForSelectedRow')
    .addItem('Regenerate selected card', 'regenerateCardForSelectedRow')
    .addItem('Assign member ID to selected row', 'assignMemberIdToSelectedRow')
    .addItem('Disable selected card', 'disableCardForSelectedRow')
    .addSeparator()
    .addItem('Preview selected card', 'previewCardForSelectedRow')
    .addItem('Email selected card', 'emailCardForSelectedRow')
    .addSeparator()
    .addItem('Create or update wallet class', 'createOrUpdateGenericClass')
    .addItem('Run setup check', 'runSetupCheck')
    .addToUi();
}

function generateCardForSelectedRow() {
  generateCardForSelectedRow_('generate');
}

function regenerateCardForSelectedRow() {
  generateCardForSelectedRow_('regenerate');
}

function generateCardForSelectedRow_(action) {
  const context = getSelectedMemberContext_();
  ensureMemberIdForRow_(context.sheet, context.row);
  const member = readMemberRow_(context.sheet, context.row);

  validateMember_(member);

  const props = getConfig_();
  if (action === 'regenerate' && !member.walletObjectId) {
    throw new Error('This row has not generated a card yet. Use Generate card first.');
  }

  const objectId = member.walletObjectId || buildObjectId_(props.issuerId, member.memberId);
  const classId = buildClassId_(props.issuerId, props.classSuffix);

  const objectPayload = buildGenericObjectPayload_(classId, objectId, member, props);
  upsertGenericObject_(objectId, objectPayload);

  const walletLink = buildSaveToWalletLink_(objectPayload);
  writeGenerationResult_(context.sheet, context.row, {
    walletObjectId: objectId,
    walletLink,
    cardState: action === 'regenerate' ? 'regenerated' : (member.walletObjectId ? 'updated' : 'generated'),
    lastError: '',
  });

  appendLog_(action, member, objectId, 'success', 'Google Wallet link created');

  SpreadsheetApp.getUi().alert('Google Wallet link created for ' + member.fullName + '.');
}

function previewCardForSelectedRow() {
  const context = getSelectedMemberContext_();
  const member = readMemberRow_(context.sheet, context.row);
  validateMember_(member);

  const membershipYear = member.membershipYear || deriveMembershipYear_(member);
  const walletLink = String(member.walletLink || '').trim();
  const safeLink = escapeHtml_(walletLink);
  const linkMarkup = walletLink
    ? '<p><a href="' + safeLink + '" target="_blank">Open Add to Google Wallet link</a></p>'
    : '<p><em>No Wallet link yet. Generate the card first.</em></p>';

  const html = HtmlService.createHtmlOutput(
    '<div style="font:14px Arial,sans-serif;padding:18px;line-height:1.5">' +
      '<h2 style="margin-top:0">Rondo membership card</h2>' +
      '<p><strong>' + escapeHtml_(member.fullName) + '</strong><br>' +
      escapeHtml_(member.membershipClass) + '<br>' +
      'Member ID: ' + escapeHtml_(member.memberId || 'Not assigned') + '<br>' +
      'Membership year: ' + escapeHtml_(membershipYear) + '<br>' +
      'Expiry: ' + escapeHtml_(formatSheetDate_(member.expiryDate)) + '</p>' +
      linkMarkup +
    '</div>'
  ).setWidth(430).setHeight(330);

  SpreadsheetApp.getUi().showModalDialog(html, 'Preview selected card');
}

function emailCardForSelectedRow() {
  const context = getSelectedMemberContext_();
  const member = readMemberRow_(context.sheet, context.row);

  if (!member.email) throw new Error('This member does not have an email address.');
  if (!member.walletLink) throw new Error('Generate the card before emailing it.');

  const ui = SpreadsheetApp.getUi();
  const response = ui.alert(
    'Email selected card',
    'Send the Google Wallet link to ' + member.email + '?',
    ui.ButtonSet.YES_NO
  );
  if (response !== ui.Button.YES) return;

  const config = getConfig_();
  const subject = config.emailSubject || 'Your Rondo Theatre membership card';
  const intro = config.emailIntro || 'Your Rondo Theatre membership card is ready.';
  const plainBody = [
    'Hello ' + member.firstName + ',',
    '',
    intro,
    '',
    member.walletLink,
    '',
    'Member ID: ' + member.memberId,
  ].join('\n');
  const htmlBody = '<p>Hello ' + escapeHtml_(member.firstName) + ',</p>' +
    '<p>' + escapeHtml_(intro) + '</p>' +
    '<p><a href="' + escapeHtml_(member.walletLink) + '">Add to Google Wallet</a></p>' +
    '<p>Member ID: ' + escapeHtml_(member.memberId) + '</p>';

  GmailApp.sendEmail(member.email, subject, plainBody, {
    htmlBody,
    name: 'The Rondo Theatre',
  });
  appendLog_('email', member, member.walletObjectId, 'success', 'Wallet link emailed to ' + member.email);
  ui.alert('Card emailed to ' + member.email + '.');
}

function assignMemberIdToSelectedRow() {
  const context = getSelectedMemberContext_();
  const memberId = ensureMemberIdForRow_(context.sheet, context.row);
  SpreadsheetApp.getUi().alert('Member ID ready: ' + memberId);
}

function disableCardForSelectedRow() {
  const context = getSelectedMemberContext_();
  const member = readMemberRow_(context.sheet, context.row);

  if (!member.walletObjectId) {
    throw new Error('This row does not have a wallet_object_id yet.');
  }

  patchGenericObject_(member.walletObjectId, { state: 'INACTIVE' });

  writeGenerationResult_(context.sheet, context.row, {
    walletObjectId: member.walletObjectId,
    walletLink: member.walletLink,
    cardState: 'disabled',
    lastError: '',
  });

  appendLog_('disable', member, member.walletObjectId, 'success', 'Object marked inactive');

  SpreadsheetApp.getUi().alert('Card disabled for ' + member.fullName + '.');
}

function createOrUpdateGenericClass() {
  const props = getConfig_();
  const classId = buildClassId_(props.issuerId, props.classSuffix);
  const payload = buildGenericClassPayload_(classId, props);

  upsertGenericClass_(classId, payload);
  SpreadsheetApp.getUi().alert('Generic class created or updated: ' + classId);
}

function runSetupCheck() {
  const props = getConfig_();
  const missing = [];

  [
    ['issuerId', props.issuerId],
    ['classSuffix', props.classSuffix],
    ['serviceAccountEmail', props.serviceAccountEmail],
    ['serviceAccountPrivateKey', props.serviceAccountPrivateKey],
    ['origin', props.origin],
  ].forEach(([label, value]) => {
    if (!value) missing.push(label);
  });

  const membersSheet = SpreadsheetApp.getActive().getSheetByName(SHEET_MEMBERS);
  const logSheet = SpreadsheetApp.getActive().getSheetByName(SHEET_LOG);
  const configSheet = SpreadsheetApp.getActive().getSheetByName(SHEET_CONFIG);

  if (!membersSheet) missing.push('Members sheet');
  if (!logSheet) missing.push('Card Log sheet');
  if (!configSheet) missing.push('Config sheet');

  if (missing.length) {
    SpreadsheetApp.getUi().alert('Setup check failed:\n- ' + missing.join('\n- '));
    return;
  }

  SpreadsheetApp.getUi().alert('Setup check passed.');
}

function getSelectedMemberContext_() {
  const sheet = SpreadsheetApp.getActiveSheet();
  if (sheet.getName() !== SHEET_MEMBERS) {
    throw new Error('Select a row on the "' + SHEET_MEMBERS + '" sheet first.');
  }

  const row = sheet.getActiveRange().getRow();
  if (row < 2) {
    throw new Error('Select a member row, not the header row.');
  }

  return { sheet, row };
}

function readMemberRow_(sheet, row) {
  const values = sheet.getRange(row, 1, 1, 21).getValues()[0];
  return {
    row,
    memberId: values[MEMBERS_COLUMNS.memberId - 1],
    firstName: values[MEMBERS_COLUMNS.firstName - 1],
    lastName: values[MEMBERS_COLUMNS.lastName - 1],
    mobilePhone: values[MEMBERS_COLUMNS.mobilePhone - 1],
    homePhone: values[MEMBERS_COLUMNS.homePhone - 1],
    email: values[MEMBERS_COLUMNS.email - 1],
    amountPaid: values[MEMBERS_COLUMNS.amountPaid - 1],
    membershipClass: values[MEMBERS_COLUMNS.membershipClass - 1],
    paymentDate: values[MEMBERS_COLUMNS.paymentDate - 1],
    membershipYear: values[MEMBERS_COLUMNS.membershipYear - 1],
    expiryDate: values[MEMBERS_COLUMNS.expiryDate - 1],
    status: values[MEMBERS_COLUMNS.status - 1],
    yearColour: values[MEMBERS_COLUMNS.yearColour - 1],
    paymentMethod: values[MEMBERS_COLUMNS.paymentMethod - 1],
    yearJoined: values[MEMBERS_COLUMNS.yearJoined - 1],
    walletObjectId: values[MEMBERS_COLUMNS.walletObjectId - 1],
    walletLink: values[MEMBERS_COLUMNS.walletLink - 1],
    cardState: values[MEMBERS_COLUMNS.cardState - 1],
    lastError: values[MEMBERS_COLUMNS.lastError - 1],
    notes: values[MEMBERS_COLUMNS.notes - 1],
    fullName: [values[MEMBERS_COLUMNS.firstName - 1], values[MEMBERS_COLUMNS.lastName - 1]]
      .filter(Boolean)
      .join(' '),
  };
}

function validateMember_(member) {
  const required = [
    ['first_name', member.firstName],
    ['last_name', member.lastName],
    ['membership_class', member.membershipClass],
    ['membership_year', member.membershipYear || deriveMembershipYear_(member)],
    ['expiry_date', member.expiryDate],
  ];

  const missing = required.filter(([, value]) => !value).map(([name]) => name);
  if (missing.length) {
    throw new Error('Missing required values: ' + missing.join(', '));
  }
}

function getConfig_() {
  const props = PropertiesService.getScriptProperties();
  const sheetConfig = getSheetConfig_();
  return {
    issuerId: props.getProperty('GW_ISSUER_ID'),
    classSuffix: props.getProperty('GW_CLASS_SUFFIX'),
    serviceAccountEmail: props.getProperty('GW_SERVICE_ACCOUNT_EMAIL'),
    serviceAccountPrivateKey: normalizePrivateKey_(props.getProperty('GW_SERVICE_ACCOUNT_PRIVATE_KEY')),
    origin: props.getProperty('GW_ORIGIN'),
    reviewStatus: props.getProperty('GW_REVIEW_STATUS') || 'UNDER_REVIEW',
    logoSourceUri: props.getProperty('GW_LOGO_SOURCE_URI') || '',
    heroSourceUri: props.getProperty('GW_HERO_SOURCE_URI') || '',
    defaultMembershipYear: sheetConfig.default_membership_year || '',
    defaultStatus: sheetConfig.default_status || 'ACTIVE',
    defaultCardState: sheetConfig.default_card_state || 'ACTIVE',
    defaultYearColour: sheetConfig.default_year_colour || '#B32025',
    emailSubject: sheetConfig.email_subject || 'Your Rondo Theatre membership card',
    emailIntro: sheetConfig.email_intro || '',
    previewBaseUrl: sheetConfig.preview_base_url || '',
    verificationBaseUrl: sheetConfig.verification_base_url || '',
    qrVerificationEnabled: String(sheetConfig.qr_verification_enabled || 'FALSE').toUpperCase() === 'TRUE',
    yearColours: getYearColours_(),
  };
}

function getSheetConfig_() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEET_CONFIG);
  if (!sheet || sheet.getLastRow() < 2) return {};

  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues();
  return rows.reduce((config, row) => {
    const key = String(row[0] || '').trim();
    if (key) config[key] = row[1];
    return config;
  }, {});
}

function getYearColours_() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEET_CONFIG);
  if (!sheet || sheet.getLastRow() < 2) return {};

  const rows = sheet.getRange(2, 4, sheet.getLastRow() - 1, 2).getValues();
  return rows.reduce((colours, row) => {
    const year = String(row[0] || '').trim();
    const colour = String(row[1] || '').trim();
    if (year && colour) colours[year] = colour;
    return colours;
  }, {});
}

function normalizePrivateKey_(value) {
  return value ? value.replace(/\\n/g, '\n') : value;
}

function buildClassId_(issuerId, classSuffix) {
  return issuerId + '.' + classSuffix;
}

function buildObjectId_(issuerId, memberId) {
  return issuerId + '.rondo_member_' + String(memberId).replace(/[^A-Za-z0-9._-]/g, '_');
}

function ensureMemberIdForRow_(sheet, row) {
  const existing = String(sheet.getRange(row, MEMBERS_COLUMNS.memberId).getValue() || '').trim();
  if (existing) {
    return existing;
  }

  const yearJoined = normalizeYear_(sheet.getRange(row, MEMBERS_COLUMNS.yearJoined).getValue());
  if (!yearJoined) {
    throw new Error('Enter a four-digit Year Joined before assigning a member ID.');
  }

  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    const current = String(sheet.getRange(row, MEMBERS_COLUMNS.memberId).getValue() || '').trim();
    if (current) return current;

    const expiryDate = sheet.getRange(row, MEMBERS_COLUMNS.expiryDate).getValue();
    const membershipYear = deriveMembershipYear_({ membershipYear: '', expiryDate });
    if (!normalizeYear_(membershipYear)) {
      throw new Error('Enter a valid Expiry date before assigning a member ID.');
    }

    const memberId = generateUniqueMemberId_(sheet, yearJoined);
    sheet
      .getRange(row, MEMBERS_COLUMNS.memberId, 1, 2)
      .setValues([[memberId, Number(membershipYear)]]);
    return memberId;
  } finally {
    lock.releaseLock();
  }
}

function generateUniqueMemberId_(sheet, yearJoined) {
  const prefix = 'RND-' + yearJoined + '-';
  const pattern = new RegExp('^' + prefix + '(\\d+)$');
  const maxSequence = Object.keys(getExistingMemberIds_(sheet)).reduce((max, id) => {
    const match = id.match(pattern);
    return match ? Math.max(max, Number(match[1])) : max;
  }, 0);
  return prefix + String(maxSequence + 1).padStart(4, '0');
}

function getExistingMemberIds_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return {};
  }

  const values = sheet.getRange(2, MEMBERS_COLUMNS.memberId, lastRow - 1, 1).getValues();
  const ids = {};
  values.forEach(([value]) => {
    const id = String(value || '').trim();
    if (id) ids[id] = true;
  });
  return ids;
}

function normalizeYear_(value) {
  const year = String(value || '').trim();
  return /^\d{4}$/.test(year) ? year : '';
}

function buildGenericClassPayload_(classId, props) {
  const payload = {
    id: classId,
    classTemplateInfo: {
      cardTemplateOverride: {
        cardRowTemplateInfos: [
          {
            threeItems: {
              startItem: {
                firstValue: {
                  fields: [{ fieldPath: "object.textModulesData['membership_type']" }],
                },
              },
              middleItem: {
                firstValue: {
                  fields: [{ fieldPath: "object.textModulesData['member_id']" }],
                },
              },
              endItem: {
                firstValue: {
                  fields: [{ fieldPath: "object.textModulesData['expiry_date']" }],
                },
              },
            },
          },
        ],
      },
    },
    reviewStatus: props.reviewStatus,
    issuerName: 'The Rondo Theatre',
    hexBackgroundColor: '#B32025',
  };

  if (props.logoSourceUri) {
    payload.logo = {
      sourceUri: {
        uri: props.logoSourceUri,
      },
    };
  }

  return payload;
}

function buildGenericObjectPayload_(classId, objectId, member, props) {
  const membershipYear = member.membershipYear || deriveMembershipYear_(member);
  const barcodeValue = ['RONDO', member.memberId, membershipYear].join('|');
  const textModulesData = [
    {
      id: 'membership_type',
      header: 'Membership Type',
      body: String(member.membershipClass),
    },
    {
      id: 'member_id',
      header: 'Membership Number',
      body: String(member.memberId),
    },
    {
      id: 'payment_date',
      header: 'Payment Date',
      body: formatSheetDate_(member.paymentDate),
    },
    {
      id: 'amount_paid',
      header: 'Amount Paid',
      body: String(member.amountPaid || ''),
    },
    {
      id: 'expiry_date',
      header: 'Valid for',
      body: String(membershipYear),
    },
    {
      id: 'website',
      header: 'Website',
      body: 'https://www.therondo.com.au',
    },
  ];

  const payload = {
    id: objectId,
    classId,
    state: mapMemberStatusToWalletState_(member.status),
    cardTitle: {
      defaultValue: {
        language: 'en-AU',
        value: 'Rondo Theatre Member',
      },
    },
    header: {
      defaultValue: {
        language: 'en-AU',
        value: member.fullName,
      },
    },
    subheader: {
      defaultValue: {
        language: 'en-AU',
        value: 'Member Name',
      },
    },
    textModulesData,
    linksModuleData: {
      uris: [
        {
          id: 'official_website',
          uri: 'https://www.therondo.com.au',
          description: 'Rondo Theatre website',
        },
      ],
    },
    barcode: {
      type: 'QR_CODE',
      value: barcodeValue,
      alternateText: 'www.therondo.com.au',
    },
    hexBackgroundColor: member.yearColour || defaultYearColour_(membershipYear, props),
  };

  if (props.logoSourceUri) {
    payload.logo = {
      sourceUri: {
        uri: props.logoSourceUri,
      },
    };
  }

  if (props.heroSourceUri) {
    payload.heroImage = {
      sourceUri: {
        uri: props.heroSourceUri,
      },
    };
  }

  return payload;
}

function mapMemberStatusToWalletState_(status) {
  const normalized = String(status || 'active').toLowerCase();
  if (normalized === 'revoked' || normalized === 'expired' || normalized === 'inactive') {
    return 'INACTIVE';
  }
  return 'ACTIVE';
}

function deriveMembershipYear_(member) {
  const fromValue = member.membershipYear;
  if (fromValue) {
    return String(fromValue);
  }

  const expiry = member.expiryDate;
  if (Object.prototype.toString.call(expiry) === '[object Date]' && !isNaN(expiry)) {
    return String(expiry.getFullYear());
  }

  const match = String(expiry || '').match(/\b(20\d{2})\b/);
  return match ? match[1] : '';
}

function defaultYearColour_(membershipYear, config) {
  const props = config || getConfig_();
  return props.yearColours[String(membershipYear)] || props.defaultYearColour || '#B32025';
}

function escapeHtml_(value) {
  return String(value == null ? '' : value)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function formatSheetDate_(value) {
  if (Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value)) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'd MMM yyyy');
  }
  return String(value || '');
}

function writeGenerationResult_(sheet, row, result) {
  const now = new Date();
  sheet.getRange(row, MEMBERS_COLUMNS.walletObjectId).setValue(result.walletObjectId || '');
  sheet.getRange(row, MEMBERS_COLUMNS.walletLink).setValue(result.walletLink || '');
  sheet.getRange(row, MEMBERS_COLUMNS.cardState).setValue(result.cardState || '');
  sheet.getRange(row, MEMBERS_COLUMNS.lastGeneratedAt).setValue(now);
  sheet.getRange(row, MEMBERS_COLUMNS.lastError).setValue(result.lastError || '');
}

function appendLog_(action, member, walletObjectId, result, message) {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEET_LOG);
  if (!sheet) return;

  let actor = '';
  try {
    actor = Session.getActiveUser().getEmail();
  } catch (err) {
    actor = '';
  }

  sheet.appendRow([
    new Date(),
    action,
    member.memberId || '',
    member.fullName || '',
    walletObjectId || '',
    result,
    message,
    actor,
  ]);
}

function buildSaveToWalletLink_(objectPayload) {
  const claims = {
    iss: getConfig_().serviceAccountEmail,
    aud: 'google',
    typ: 'savetowallet',
    origins: [getConfig_().origin],
    payload: {
      genericObjects: [objectPayload],
    },
  };

  const jwt = signJwt_(claims);
  return 'https://pay.google.com/gp/v/save/' + jwt;
}

function signJwt_(claims) {
  const config = getConfig_();
  const header = {
    alg: 'RS256',
    typ: 'JWT',
  };

  const encodedHeader = base64UrlEncode_(JSON.stringify(header));
  const encodedClaims = base64UrlEncode_(JSON.stringify(claims));
  const signingInput = encodedHeader + '.' + encodedClaims;

  const signature = Utilities.computeRsaSha256Signature(signingInput, config.serviceAccountPrivateKey);
  const encodedSignature = Utilities.base64EncodeWebSafe(signature).replace(/=+$/g, '');

  return signingInput + '.' + encodedSignature;
}

function base64UrlEncode_(value) {
  return Utilities.base64EncodeWebSafe(value).replace(/=+$/g, '');
}

function upsertGenericClass_(classId, payload) {
  const existing = fetchWalletResource_('genericClass/' + encodeURIComponent(classId), 'get', null, true);
  if (existing && existing.id) {
    fetchWalletResource_('genericClass/' + encodeURIComponent(classId), 'put', payload);
    return;
  }

  fetchWalletResource_('genericClass', 'post', payload);
}

function upsertGenericObject_(objectId, payload) {
  const existing = fetchWalletResource_('genericObject/' + encodeURIComponent(objectId), 'get', null, true);
  if (existing && existing.id) {
    fetchWalletResource_('genericObject/' + encodeURIComponent(objectId), 'put', payload);
    return;
  }

  fetchWalletResource_('genericObject', 'post', payload);
}

function getGenericObject_(objectId) {
  return fetchWalletResource_('genericObject/' + encodeURIComponent(objectId), 'get');
}

function patchGenericObject_(objectId, payload) {
  return fetchWalletResource_('genericObject/' + encodeURIComponent(objectId), 'patch', payload);
}

function fetchWalletResource_(path, method, payload, suppressNotFound) {
  const token = getAccessToken_();
  const url = 'https://walletobjects.googleapis.com/walletobjects/v1/' + path;
  const options = {
    method: method.toUpperCase(),
    headers: {
      Authorization: 'Bearer ' + token,
    },
    muteHttpExceptions: true,
  };

  if (payload) {
    options.contentType = 'application/json';
    options.payload = JSON.stringify(payload);
  }

  const response = UrlFetchApp.fetch(url, options);
  const status = response.getResponseCode();
  const body = response.getContentText();

  if (suppressNotFound && status === 404) {
    return null;
  }

  if (status < 200 || status >= 300) {
    throw new Error('Wallet API error ' + status + ': ' + body);
  }

  return body ? JSON.parse(body) : {};
}

function getAccessToken_() {
  const config = getConfig_();
  const now = Math.floor(Date.now() / 1000);
  const claims = {
    iss: config.serviceAccountEmail,
    scope: 'https://www.googleapis.com/auth/wallet_object.issuer',
    aud: 'https://oauth2.googleapis.com/token',
    exp: now + 3600,
    iat: now,
  };

  const assertion = signJwt_(claims);
  const response = UrlFetchApp.fetch('https://oauth2.googleapis.com/token', {
    method: 'post',
    payload: {
      grant_type: 'urn:ietf:params:oauth:grant-type:jwt-bearer',
      assertion,
    },
    muteHttpExceptions: true,
  });

  const status = response.getResponseCode();
  const body = response.getContentText();
  if (status < 200 || status >= 300) {
    throw new Error('OAuth token error ' + status + ': ' + body);
  }

  return JSON.parse(body).access_token;
}
