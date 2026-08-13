/**
 * Rondo Theatre - Google Wallet MVP
 * Version: 0.4.2
 *
 * Bind this script to the membership spreadsheet.
 * Then add the required Script Properties described in the companion guide.
 */

const SHEET_MEMBERS = 'Members';
const SHEET_SEASON_PASS = 'Season Pass';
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
  walletObjectId: 14,
  walletLink: 15,
  cardState: 16,
  lastGeneratedAt: 17,
  lastError: 18,
  notes: 19,
};


const SEASON_PASS_COLUMNS = {
  firstName: 1,
  lastName: 2,
  seasonPassType: 3,
  redemptionCode: 4,
  mobilePhone: 5,
  email: 6,
  amountPaid: 7,
  paymentDate: 8,
  expiryDate: 9,
  memberId: 10,
  seasonYear: 11,
  walletObjectId: 12,
  walletLink: 13,
  cardState: 14,
  lastGeneratedAt: 15,
  lastError: 16,
  notes: 17,
};

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  const membershipMenu = ui.createMenu('Membership cards')
    .addItem('Generate cards for selected row(s)', 'generateCardForSelectedRow')
    .addItem('Regenerate selected card(s)', 'regenerateCardForSelectedRow')
    .addItem('Assign member IDs to selected row(s)', 'assignMemberIdToSelectedRow')
    .addItem('Disable selected card(s)', 'disableCardForSelectedRow')
    .addSeparator()
    .addItem('Preview selected card(s)', 'previewCardForSelectedRow')
    .addItem('Email selected card(s)', 'emailCardForSelectedRow');
  const seasonPassMenu = ui.createMenu('Season Pass cards')
    .addItem('Generate passes for selected row(s)', 'generateSeasonPassForSelectedRow')
    .addItem('Regenerate selected pass(es)', 'regenerateSeasonPassForSelectedRow')
    .addItem('Disable selected pass(es)', 'disableSeasonPassForSelectedRow')
    .addSeparator()
    .addItem('Preview selected pass(es)', 'previewSeasonPassForSelectedRow')
    .addItem('Email selected pass(es)', 'emailSeasonPassForSelectedRow');

  ui.createMenu('Rondo Cards')
    .addSubMenu(membershipMenu)
    .addSubMenu(seasonPassMenu)
    .addSeparator()
    .addItem('Create or update wallet classes', 'createOrUpdateGenericClass')
    .addItem('Run setup check', 'runSetupCheck')
    .addToUi();
}

function generateCardForSelectedRow() {
  processSelectedMembers_('generate', 'Generate cards', (context) => {
    return generateCardForRow_(context, 'generate');
  });
}

function regenerateCardForSelectedRow() {
  processSelectedMembers_('regenerate', 'Regenerate cards', (context) => {
    return generateCardForRow_(context, 'regenerate');
  });
}

function generateCardForRow_(context, action) {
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
    cardState: action === 'regenerate'
      ? 'regenerated'
      : (member.walletObjectId ? 'updated' : 'generated'),
    lastError: '',
  });

  appendLog_(action, member, objectId, 'success', 'Google Wallet link created');
  return member.fullName || ('Row ' + context.row);
}

function previewCardForSelectedRow() {
  const contexts = getSelectedMemberContexts_();
  const cards = contexts.map((context) => {
    try {
      const member = readMemberRow_(context.sheet, context.row);
      validateMember_(member);

      const membershipYear = member.membershipYear || deriveMembershipYear_(member);
      const walletLink = String(member.walletLink || '').trim();
      const linkMarkup = walletLink
        ? '<a href="' + escapeHtml_(walletLink) + '" target="_blank">Open Add to Google Wallet link</a>'
        : '<em>No Wallet link yet. Generate the card first.</em>';

      return '<section style="border-bottom:1px solid #ddd;padding:0 0 14px;margin:0 0 14px">' +
        '<strong>' + escapeHtml_(member.fullName) + '</strong><br>' +
        'Membership type: ' + escapeHtml_(member.membershipClass) + '<br>' +
        'Membership number: ' + escapeHtml_(member.memberId || 'Not assigned') + '<br>' +
        'Membership year: ' + escapeHtml_(membershipYear) + '<br>' +
        'Expiry: ' + escapeHtml_(formatSheetDate_(member.expiryDate)) + '<br>' +
        linkMarkup +
        '</section>';
    } catch (err) {
      return '<section style="border-bottom:1px solid #ddd;padding:0 0 14px;margin:0 0 14px;color:#a00">' +
        '<strong>Row ' + context.row + '</strong><br>' + escapeHtml_(errorMessage_(err)) +
        '</section>';
    }
  });

  const html = HtmlService.createHtmlOutput(
    '<div style="font:14px Arial,sans-serif;padding:18px;line-height:1.5">' +
      '<h2 style="margin-top:0">Selected membership cards (' + contexts.length + ')</h2>' +
      cards.join('') +
    '</div>'
  ).setWidth(520).setHeight(Math.min(650, 180 + (contexts.length * 150)));

  SpreadsheetApp.getUi().showModalDialog(html, 'Preview selected cards');
}

function emailCardForSelectedRow() {
  const contexts = getSelectedMemberContexts_();
  const ui = SpreadsheetApp.getUi();
  const response = ui.alert(
    'Email selected cards',
    'Send Wallet links for ' + contexts.length + ' selected member row(s)? Each valid row will receive one email.',
    ui.ButtonSet.YES_NO
  );
  if (response !== ui.Button.YES) return;

  processSelectedMembers_('email', 'Email cards', (context) => {
    const member = readMemberRow_(context.sheet, context.row);
    if (!member.email) throw new Error('This member does not have an email address.');
    if (!member.walletLink) throw new Error('Generate the card before emailing it.');

    sendCardEmail_(member);
    appendLog_('email', member, member.walletObjectId, 'success', 'Wallet link emailed to ' + member.email);
    return member.fullName + ' — ' + member.email;
  });
}

function sendCardEmail_(member) {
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
}

function assignMemberIdToSelectedRow() {
  processSelectedMembers_('assign_id', 'Assign membership numbers', (context) => {
    const memberId = ensureMemberIdForRow_(context.sheet, context.row);
    return 'Row ' + context.row + ' — ' + memberId;
  });
}

function disableCardForSelectedRow() {
  const contexts = getSelectedMemberContexts_();
  const ui = SpreadsheetApp.getUi();
  const response = ui.alert(
    'Disable selected cards',
    'Mark cards inactive for ' + contexts.length + ' selected member row(s)?',
    ui.ButtonSet.YES_NO
  );
  if (response !== ui.Button.YES) return;

  processSelectedMembers_('disable', 'Disable cards', (context) => {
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
    return member.fullName || ('Row ' + context.row);
  });
}


function generateSeasonPassForSelectedRow() {
  processSelectedSeasonPasses_('season_pass_generate', 'Generate Season Passes', (context) => {
    return generateSeasonPassForRow_(context, 'generate');
  });
}

function regenerateSeasonPassForSelectedRow() {
  processSelectedSeasonPasses_('season_pass_regenerate', 'Regenerate Season Passes', (context) => {
    return generateSeasonPassForRow_(context, 'regenerate');
  });
}

function generateSeasonPassForRow_(context, action) {
  const pass = readSeasonPassRow_(context.sheet, context.row);
  validateSeasonPass_(pass);

  const props = getConfig_();
  if (action === 'regenerate' && !pass.walletObjectId) {
    throw new Error('This row has not generated a Season Pass yet. Use Generate first.');
  }

  const objectId = pass.walletObjectId || buildSeasonPassObjectId_(props.issuerId, pass);
  const classId = buildSeasonPassClassId_(props.issuerId, props.classSuffix);
  const objectPayload = buildSeasonPassObjectPayload_(classId, objectId, pass, props);

  upsertGenericObject_(objectId, objectPayload);

  const walletLink = buildSaveToWalletLink_(objectPayload);
  writeSeasonPassGenerationResult_(context.sheet, context.row, {
    walletObjectId: objectId,
    walletLink,
    cardState: action === 'regenerate'
      ? 'regenerated'
      : (pass.walletObjectId ? 'updated' : 'generated'),
    lastError: '',
  });

  appendLog_(action === 'regenerate' ? 'season_pass_regenerate' : 'season_pass_generate',
    pass, objectId, 'success', 'Season Pass Wallet link created');
  return pass.fullName || ('Row ' + context.row);
}

function previewSeasonPassForSelectedRow() {
  const contexts = getSelectedSeasonPassContexts_();
  const cards = contexts.map((context) => {
    try {
      const pass = readSeasonPassRow_(context.sheet, context.row);
      validateSeasonPass_(pass);

      const walletLink = String(pass.walletLink || '').trim();
      const linkMarkup = walletLink
        ? '<a href="' + escapeHtml_(walletLink) + '" target="_blank">Open Add to Google Wallet link</a>'
        : '<em>No Wallet link yet. Generate the Season Pass first.</em>';

      return '<section style="border-bottom:1px solid #ddd;padding:0 0 14px;margin:0 0 14px">' +
        '<strong>' + escapeHtml_(pass.fullName) + '</strong><br>' +
        'Season Pass: ' + escapeHtml_(pass.seasonPassType) + '<br>' +
        'Redemption code: <strong>' + escapeHtml_(pass.redemptionCode) + '</strong><br>' +
        'Amount paid: ' + escapeHtml_(formatAmount_(pass.amountPaid)) + '<br>' +
        'Paid date: ' + escapeHtml_(formatSheetDate_(pass.paymentDate)) + '<br>' +
        'Valid until: ' + escapeHtml_(pass.seasonYear) + '<br>' +
        linkMarkup +
        '</section>';
    } catch (err) {
      return '<section style="border-bottom:1px solid #ddd;padding:0 0 14px;margin:0 0 14px;color:#a00">' +
        '<strong>Row ' + context.row + '</strong><br>' + escapeHtml_(errorMessage_(err)) +
        '</section>';
    }
  });

  const html = HtmlService.createHtmlOutput(
    '<div style="font:14px Arial,sans-serif;padding:18px;line-height:1.5">' +
      '<h2 style="margin-top:0">Selected Season Passes (' + contexts.length + ')</h2>' +
      cards.join('') +
    '</div>'
  ).setWidth(520).setHeight(Math.min(650, 190 + (contexts.length * 170)));

  SpreadsheetApp.getUi().showModalDialog(html, 'Preview selected Season Passes');
}

function emailSeasonPassForSelectedRow() {
  const contexts = getSelectedSeasonPassContexts_();
  const ui = SpreadsheetApp.getUi();
  const response = ui.alert(
    'Email selected Season Passes',
    'Send Wallet links for ' + contexts.length + ' selected Season Pass row(s)? Each valid row will receive one email.',
    ui.ButtonSet.YES_NO
  );
  if (response !== ui.Button.YES) return;

  processSelectedSeasonPasses_('season_pass_email', 'Email Season Passes', (context) => {
    const pass = readSeasonPassRow_(context.sheet, context.row);
    validateSeasonPass_(pass);
    if (!pass.email) throw new Error('This member does not have an email address.');
    if (!pass.walletLink) throw new Error('Generate the Season Pass before emailing it.');

    sendSeasonPassEmail_(pass);
    appendLog_('season_pass_email', pass, pass.walletObjectId, 'success',
      'Season Pass Wallet link emailed to ' + pass.email);
    return pass.fullName + ' — ' + pass.email;
  });
}

function sendSeasonPassEmail_(pass) {
  const config = getConfig_();
  const subject = config.seasonPassEmailSubject || 'Your Rondo Theatre Season Pass';
  const intro = config.seasonPassEmailIntro || 'Your Rondo Theatre Season Pass is ready.';
  const plainBody = [
    'Hello ' + pass.firstName + ',',
    '',
    intro,
    '',
    pass.walletLink,
    '',
    'Season Pass: ' + pass.seasonPassType,
    'Redemption code: ' + pass.redemptionCode,
    'Valid until: ' + pass.seasonYear,
  ].join('\n');
  const htmlBody = '<p>Hello ' + escapeHtml_(pass.firstName) + ',</p>' +
    '<p>' + escapeHtml_(intro) + '</p>' +
    '<p><a href="' + escapeHtml_(pass.walletLink) + '">Add Season Pass to Google Wallet</a></p>' +
    '<p>Season Pass: ' + escapeHtml_(pass.seasonPassType) + '<br>' +
    'Redemption code: <strong>' + escapeHtml_(pass.redemptionCode) + '</strong><br>' +
    'Valid until: ' + escapeHtml_(pass.seasonYear) + '</p>';

  GmailApp.sendEmail(pass.email, subject, plainBody, {
    htmlBody,
    name: 'The Rondo Theatre',
  });
}

function disableSeasonPassForSelectedRow() {
  const contexts = getSelectedSeasonPassContexts_();
  const ui = SpreadsheetApp.getUi();
  const response = ui.alert(
    'Disable selected Season Passes',
    'Mark Season Passes inactive for ' + contexts.length + ' selected row(s)?',
    ui.ButtonSet.YES_NO
  );
  if (response !== ui.Button.YES) return;

  processSelectedSeasonPasses_('season_pass_disable', 'Disable Season Passes', (context) => {
    const pass = readSeasonPassRow_(context.sheet, context.row);
    if (isNoSeasonPass_(pass.seasonPassType)) {
      throw new Error('Season Pass Type is "-"; this member does not have a Season Pass.');
    }
    if (!pass.walletObjectId) {
      throw new Error('This row does not have a Season Pass wallet_object_id yet.');
    }

    patchGenericObject_(pass.walletObjectId, { state: 'INACTIVE' });
    writeSeasonPassGenerationResult_(context.sheet, context.row, {
      walletObjectId: pass.walletObjectId,
      walletLink: pass.walletLink,
      cardState: 'disabled',
      lastError: '',
    });

    appendLog_('season_pass_disable', pass, pass.walletObjectId, 'success',
      'Season Pass object marked inactive');
    return pass.fullName || ('Row ' + context.row);
  });
}

function processSelectedSeasonPasses_(action, title, handler) {
  const contexts = getSelectedSeasonPassContexts_();
  const successes = [];
  const errors = [];

  contexts.forEach((context) => {
    try {
      successes.push(handler(context));
    } catch (err) {
      const message = errorMessage_(err);
      errors.push('Row ' + context.row + ': ' + message);
      context.sheet.getRange(context.row, SEASON_PASS_COLUMNS.lastError).setValue(message);

      try {
        const pass = readSeasonPassRow_(context.sheet, context.row);
        appendLog_(action, pass, pass.walletObjectId, 'error', message);
      } catch (logError) {
        // Keep processing the remaining selected rows even if error logging fails.
      }
    }
  });

  showBatchResult_(title, contexts.length, successes, errors);
}

function getSelectedSeasonPassContexts_() {
  const contexts = getSelectedRowContexts_(SHEET_SEASON_PASS, 'Season Pass');
  const eligible = contexts.filter((context) => {
    const pass = readSeasonPassRow_(context.sheet, context.row);
    return !isNoSeasonPass_(pass.seasonPassType);
  });
  if (!eligible.length) {
    throw new Error('None of the selected rows has a Season Pass. Choose Bronze, Silver, or Gold first.');
  }
  return eligible;
}

function readSeasonPassRow_(sheet, row) {
  const values = sheet.getRange(row, 1, 1, SEASON_PASS_COLUMNS.notes).getValues()[0];
  return {
    row,
    memberId: values[SEASON_PASS_COLUMNS.memberId - 1],
    firstName: values[SEASON_PASS_COLUMNS.firstName - 1],
    lastName: values[SEASON_PASS_COLUMNS.lastName - 1],
    seasonPassType: values[SEASON_PASS_COLUMNS.seasonPassType - 1],
    redemptionCode: values[SEASON_PASS_COLUMNS.redemptionCode - 1],
    mobilePhone: values[SEASON_PASS_COLUMNS.mobilePhone - 1],
    email: values[SEASON_PASS_COLUMNS.email - 1],
    amountPaid: values[SEASON_PASS_COLUMNS.amountPaid - 1],
    paymentDate: values[SEASON_PASS_COLUMNS.paymentDate - 1],
    expiryDate: values[SEASON_PASS_COLUMNS.expiryDate - 1],
    seasonYear: values[SEASON_PASS_COLUMNS.seasonYear - 1],
    walletObjectId: values[SEASON_PASS_COLUMNS.walletObjectId - 1],
    walletLink: values[SEASON_PASS_COLUMNS.walletLink - 1],
    cardState: values[SEASON_PASS_COLUMNS.cardState - 1],
    lastError: values[SEASON_PASS_COLUMNS.lastError - 1],
    notes: values[SEASON_PASS_COLUMNS.notes - 1],
    fullName: [values[SEASON_PASS_COLUMNS.firstName - 1], values[SEASON_PASS_COLUMNS.lastName - 1]]
      .filter(Boolean)
      .join(' '),
  };
}

function validateSeasonPass_(pass) {
  if (isNoSeasonPass_(pass.seasonPassType)) {
    throw new Error('Season Pass Type is "-"; this member does not have a Season Pass.');
  }

  const allowedTypes = ['Bronze', 'Silver', 'Gold'];
  if (allowedTypes.indexOf(String(pass.seasonPassType)) === -1) {
    throw new Error('Season Pass Type must be Bronze, Silver, or Gold.');
  }

  const required = [
    ['first_name', pass.firstName],
    ['last_name', pass.lastName],
    ['redemption_code', pass.redemptionCode],
    ['season_year', normalizeSeasonYear_(pass.seasonYear)],
    ['member_id', pass.memberId],
  ];
  const missing = required.filter(([, value]) => !value).map(([name]) => name);
  if (missing.length) {
    throw new Error('Missing required values: ' + missing.join(', '));
  }
}

function isNoSeasonPass_(value) {
  return !String(value || '').trim() || String(value).trim() === '-';
}

function normalizeSeasonYear_(value) {
  const year = String(value || '').trim();
  return /^20\d{2}$/.test(year) ? year : '';
}

function buildSeasonPassClassId_(issuerId, classSuffix) {
  return issuerId + '.' + classSuffix + '_season_pass';
}

function buildSeasonPassObjectId_(issuerId, pass) {
  const key = [pass.memberId, normalizeSeasonYear_(pass.seasonYear) || 'current'].join('_');
  return issuerId + '.rondo_season_pass_' + key.replace(/[^A-Za-z0-9._-]/g, '_');
}

function buildSeasonPassClassPayload_(classId, props) {
  const payload = {
    id: classId,
    classTemplateInfo: {
      cardTemplateOverride: {
        cardRowTemplateInfos: [
          {
            threeItems: {
              startItem: {
                firstValue: {
                  fields: [{ fieldPath: "object.textModulesData['season_pass_type']" }],
                },
              },
              middleItem: {
                firstValue: {
                  fields: [{ fieldPath: "object.textModulesData['redemption_code']" }],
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
    payload.logo = { sourceUri: { uri: props.logoSourceUri } };
  }
  return payload;
}

function buildSeasonPassObjectPayload_(classId, objectId, pass, props) {
  const textModulesData = [
    {
      id: 'season_pass_type',
      header: 'Season Pass',
      body: String(pass.seasonPassType),
    },
    {
      id: 'redemption_code',
      header: 'Redemption Code',
      body: String(pass.redemptionCode),
    },
    {
      id: 'amount_paid',
      header: 'Amount Paid',
      body: formatAmount_(pass.amountPaid),
    },
    {
      id: 'payment_date',
      header: 'Paid Date',
      body: formatSheetDate_(pass.paymentDate),
    },
    {
      id: 'expiry_date',
      header: 'Valid until',
      body: String(pass.seasonYear),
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
    state: mapMemberStatusToWalletState_(props.defaultStatus),
    cardTitle: {
      defaultValue: {
        language: 'en-AU',
        value: 'Rondo Theatre Season Pass',
      },
    },
    header: {
      defaultValue: {
        language: 'en-AU',
        value: pass.fullName,
      },
    },
    subheader: {
      defaultValue: {
        language: 'en-AU',
        value: 'Pass Holder',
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
    hexBackgroundColor: defaultYearColour_(
      pass.seasonYear,
      props
    ),
  };

  if (props.logoSourceUri) {
    payload.logo = { sourceUri: { uri: props.logoSourceUri } };
  }
  if (props.heroSourceUri) {
    payload.heroImage = { sourceUri: { uri: props.heroSourceUri } };
  }
  return payload;
}

function writeSeasonPassGenerationResult_(sheet, row, result) {
  const now = new Date();
  sheet.getRange(row, SEASON_PASS_COLUMNS.walletObjectId).setValue(result.walletObjectId || '');
  sheet.getRange(row, SEASON_PASS_COLUMNS.walletLink).setValue(result.walletLink || '');
  sheet.getRange(row, SEASON_PASS_COLUMNS.cardState).setValue(result.cardState || '');
  sheet.getRange(row, SEASON_PASS_COLUMNS.lastGeneratedAt).setValue(now);
  sheet.getRange(row, SEASON_PASS_COLUMNS.lastError).setValue(result.lastError || '');
}

function formatAmount_(value) {
  if (typeof value === 'number' && !isNaN(value)) {
    return String.fromCharCode(36) + value.toFixed(2);
  }
  return String(value || '');
}

function processSelectedMembers_(action, title, handler) {
  const contexts = getSelectedMemberContexts_();
  const successes = [];
  const errors = [];

  contexts.forEach((context) => {
    try {
      successes.push(handler(context));
    } catch (err) {
      const message = errorMessage_(err);
      errors.push('Row ' + context.row + ': ' + message);
      context.sheet.getRange(context.row, MEMBERS_COLUMNS.lastError).setValue(message);

      try {
        const member = readMemberRow_(context.sheet, context.row);
        appendLog_(action, member, member.walletObjectId, 'error', message);
      } catch (logError) {
        // Keep processing the remaining selected rows even if error logging fails.
      }
    }
  });

  showBatchResult_(title, contexts.length, successes, errors);
}

function showBatchResult_(title, total, successes, errors) {
  const lines = [
    'Selected rows: ' + total,
    'Successful: ' + successes.length,
    'Failed: ' + errors.length,
  ];

  if (successes.length) {
    lines.push('', 'Completed:', ...successes.slice(0, 10).map((value) => '- ' + value));
    if (successes.length > 10) lines.push('- …and ' + (successes.length - 10) + ' more');
  }

  if (errors.length) {
    lines.push('', 'Errors:', ...errors.slice(0, 10).map((value) => '- ' + value));
    if (errors.length > 10) lines.push('- …and ' + (errors.length - 10) + ' more');
  }

  SpreadsheetApp.getUi().alert(title, lines.join('\n'), SpreadsheetApp.getUi().ButtonSet.OK);
}

function errorMessage_(err) {
  return err && err.message ? String(err.message) : String(err || 'Unknown error');
}

function createOrUpdateGenericClass() {
  const props = getConfig_();
  const classId = buildClassId_(props.issuerId, props.classSuffix);
  const payload = buildGenericClassPayload_(classId, props);
  const seasonPassClassId = buildSeasonPassClassId_(props.issuerId, props.classSuffix);
  const seasonPassPayload = buildSeasonPassClassPayload_(seasonPassClassId, props);

  upsertGenericClass_(classId, payload);
  upsertGenericClass_(seasonPassClassId, seasonPassPayload);
  SpreadsheetApp.getUi().alert(
    'Wallet classes created or updated:\n- ' + classId + '\n- ' + seasonPassClassId
  );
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
  const seasonPassSheet = SpreadsheetApp.getActive().getSheetByName(SHEET_SEASON_PASS);
  const logSheet = SpreadsheetApp.getActive().getSheetByName(SHEET_LOG);
  const configSheet = SpreadsheetApp.getActive().getSheetByName(SHEET_CONFIG);

  if (!membersSheet) missing.push('Members sheet');
  if (!seasonPassSheet) missing.push('Season Pass sheet');
  if (!logSheet) missing.push('Card Log sheet');
  if (!configSheet) missing.push('Config sheet');

  if (missing.length) {
    SpreadsheetApp.getUi().alert('Setup check failed:\n- ' + missing.join('\n- '));
    return;
  }

  SpreadsheetApp.getUi().alert('Setup check passed.');
}

function getSelectedRowContexts_(sheetName, rowLabel) {
  const spreadsheet = SpreadsheetApp.getActive();
  const sheet = spreadsheet.getActiveSheet();
  if (sheet.getName() !== sheetName) {
    throw new Error('Select ' + rowLabel + ' rows on the "' + sheetName + '" sheet first.');
  }

  const activeRangeList = spreadsheet.getActiveRangeList();
  const ranges = activeRangeList
    ? activeRangeList.getRanges()
    : [sheet.getActiveRange()].filter(Boolean);
  const selectedRows = {};

  ranges.forEach((range) => {
    const firstRow = range.getRow();
    const lastRow = range.getLastRow();
    for (let row = Math.max(2, firstRow); row <= lastRow; row += 1) {
      selectedRows[row] = true;
    }
  });

  const rows = Object.keys(selectedRows)
    .map(Number)
    .sort((a, b) => a - b);

  if (!rows.length) {
    throw new Error('Select at least one ' + rowLabel + ' row below the header.');
  }

  return rows.map((row) => ({ sheet, row }));
}

function getSelectedMemberContexts_() {
  return getSelectedRowContexts_(SHEET_MEMBERS, 'member');
}

function readMemberRow_(sheet, row) {
  const values = sheet.getRange(row, 1, 1, MEMBERS_COLUMNS.notes).getValues()[0];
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
    seasonPassEmailSubject: sheetConfig.season_pass_email_subject || 'Your Rondo Theatre Season Pass',
    seasonPassEmailIntro: sheetConfig.season_pass_email_intro || '',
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
    state: mapMemberStatusToWalletState_(props.defaultStatus),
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
    hexBackgroundColor: defaultYearColour_(membershipYear, props),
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
