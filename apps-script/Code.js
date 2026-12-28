/**
 * Multi-Domain Workspace Schema Bootstrapper (Natural Keys + Staging Edition)
 * Menu: HOA Schema > Build / Sync Schema
 */
const SCHEMA_VERSION = 'v1.0.0-2026-12-27'; // Dynamic MATCH, optional address labels, label audit

const SEVERITY_COLORS = Object.freeze({
  DUPLICATE_KEY: '#FDE8E8',
  ORPHAN_KEY: '#FEF3C7',
  DUPLICATE_PRIMARY: '#FFEDD5',
});

const GOOGLE_CONTACTS_HEADERS = [
  'First Name', 'Middle Name', 'Last Name', 'Phonetic First Name', 'Phonetic Middle Name',
  'Phonetic Last Name', 'Name Prefix', 'Name Suffix', 'Nickname', 'File As',
  'Organization Name', 'Organization Title', 'Organization Department', 'Birthday', 'Notes',
  'Photo', 'Labels', 'E-mail 1 - Label', 'E-mail 1 - Value', 'E-mail 2 - Label',
  'E-mail 2 - Value', 'Phone 1 - Label', 'Phone 1 - Value', 'Phone 2 - Label', 'Phone 2 - Value',
  'Phone 3 - Label', 'Phone 3 - Value', 'Phone 4 - Label', 'Phone 4 - Value', 'Phone 5 - Label',
  'Phone 5 - Value', 'Phone 6 - Label', 'Phone 6 - Value', 'Address 1 - Label', 'Address 1 - Formatted',
  'Address 1 - Street', 'Address 1 - City', 'Address 1 - PO Box', 'Address 1 - Region', 'Address 1 - Postal Code',
  'Address 1 - Country', 'Address 1 - Extended Address', 'Address 2 - Label', 'Address 2 - Formatted', 'Address 2 - Street',
  'Address 2 - City', 'Address 2 - PO Box', 'Address 2 - Region', 'Address 2 - Postal Code', 'Address 2 - Country',
  'Address 2 - Extended Address', 'Relation 1 - Label', 'Relation 1 - Value', 'Relation 2 - Label', 'Relation 2 - Value',
  'Website 1 - Label', 'Website 1 - Value', 'Website 2 - Label', 'Website 2 - Value', 'Custom Field 1 - Label',
  'Custom Field 1 - Value', 'Custom Field 2 - Label', 'Custom Field 2 - Value', 'Custom Field 3 - Label', 'Custom Field 3 - Value',
];

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('HOA Schema')
    .addItem('Build / Sync Schema', 'buildWorkspaceSchema')
    .addItem('Refresh Import Formulas', 'refreshImportFormulas')
    .addItem('Rebuild Views Only', 'rebuildSchemaViews')
    .addItem('Audit Unmapped Labels', 'auditUnmappedLabels')
    .addToUi();
}

function buildWorkspaceSchema() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const builder = new SchemaBuilder(ss);

  builder.ensureRefLists();
  builder.ensureCoreTabs();
  builder.seedInitialData();
  builder.applyValidationsAndFormatting();
  builder.rebuildImportFormulas();
  builder.rebuildViews();

  ss.toast('Workspace schema (natural keys + staging) is ready.', 'HOA Schema', 6);
}

function refreshImportFormulas() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const builder = new SchemaBuilder(ss);
  const check = builder.validateStageHeaders();
  if (!check.ok) {
    ss.toast(
      `Stage_Google_Contacts missing headers: ${check.missing.slice(0, 4).join(', ')}`,
      'HOA Schema Warning',
      8
    );
  }
  builder.rebuildImportFormulas();
  ss.toast('No-script import preview formulas refreshed.', 'HOA Schema', 4);
}

function rebuildSchemaViews() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  new SchemaBuilder(ss).rebuildViews();
  ss.toast('Read-only view tabs refreshed.', 'HOA Schema', 4);
}

function auditUnmappedLabels() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  new SchemaBuilder(ss).auditUnmappedLabels();
}

class TabSpec {
  constructor(name, headers, isView = false) {
    this.name = name;
    this.headers = headers;
    this.isView = isView;
  }
}

class SchemaBuilder {
  constructor(ss) {
    this.ss = ss;
    this.specs = {
      // Ingestion & no-script unpivot layer
      Stage_Google_Contacts: new TabSpec('Stage_Google_Contacts', GOOGLE_CONTACTS_HEADERS),
      Import_Contacts_Ready: new TabSpec('Import_Contacts_Ready', [
        'Contact_Key', 'Contact_Type', 'Display_Name', 'Status', 'Domain_Code', 'Notes'
      ], true),
      Import_Emails_Ready: new TabSpec('Import_Emails_Ready', [
        'Contact_Key', 'Email_Address', 'Email_Type', 'Is_Primary', 'Opt_In_Comms'
      ], true),
      Import_Phones_Ready: new TabSpec('Import_Phones_Ready', [
        'Contact_Key', 'Phone_Number', 'Phone_Type', 'Is_Primary'
      ], true),
      Import_Addresses_Ready: new TabSpec('Import_Addresses_Ready', [
        'Contact_Key', 'Address_Type', 'Street_Address', 'City', 'State', 'Postal_Code', 'Country', 'Is_Primary'
      ], true),
      Import_Labels_Ready: new TabSpec('Import_Labels_Ready', [
        'Contact_Key', 'Domain_Code', 'Raw_Label', 'Mapped_Label_Code'
      ], true),

      // Core Workspace tables (natural keys)
      Domains: new TabSpec('Domains', ['Domain_Code', 'Domain_Name', 'Description']),
      Contacts: new TabSpec('Contacts', [
        'Contact_Key', 'Contact_Type', 'Display_Name', 'Given_Name', 'Family_Name', 'Organization', 'Status', 'Notes'
      ]),
      Contact_Emails: new TabSpec('Contact_Emails', [
        'Contact_Key', 'Email_Address', 'Email_Type', 'Is_Primary', 'Opt_In_Comms'
      ]),
      Contact_Phones: new TabSpec('Contact_Phones', [
        'Contact_Key', 'Phone_Number', 'Phone_Type', 'Is_Primary'
      ]),
      Contact_Addresses: new TabSpec('Contact_Addresses', [
        'Contact_Key', 'Property_Key', 'Address_Type',
        'Street_Address', 'City', 'State', 'Postal_Code', 'Country', 'Is_Primary'
      ]),
      Contact_URLs: new TabSpec('Contact_URLs', [
        'Contact_Key', 'URL_Type', 'URL'
      ]),
      Contact_Labels: new TabSpec('Contact_Labels', [
        'Contact_Key', 'Domain_Code', 'Label_Code'
      ]),
      Contact_Memberships: new TabSpec('Contact_Memberships', [
        'Contact_Key', 'Group_Resource_Name', 'Label_Name'
      ]),
      Properties: new TabSpec('Properties', [
        'Property_Key', 'Domain_Code', 'Street_Address', 'City', 'State', 'Postal_Code', 'Country', 'Building_Code', 'Unit_Code'
      ]),
      Property_Roles: new TabSpec('Property_Roles', [
        'Property_Key', 'Contact_Key', 'Role_Type', 'Officer_Title', 'Entry_Permission', 'Effective_Start', 'Effective_End'
      ]),
      Proposals: new TabSpec('Proposals', [
        'Proposal_Key', 'Domain_Code', 'Title', 'Category', 'Submitted_By_Contact_Key', 'Proposed_Date', 'Target_Season', 'Est_Cost_Low', 'Est_Cost_High', 'Status', 'Summary'
      ]),
      Proposal_Contributors: new TabSpec('Proposal_Contributors', [
        'Proposal_Key', 'Contact_Key', 'Contribution_Type', 'Notes'
      ]),
      Comms_Templates: new TabSpec('Comms_Templates', [
        'Template_Key', 'Domain_Code', 'Template_Name', 'Default_Audience', 'Subject_Template', 'Body_Template', 'Active'
      ]),

      // Google Calendar & Google Tasks interoperability
      Events: new TabSpec('Events', [
        'Event_Key', 'Domain_Code', 'Title', 'Start_DateTime', 'End_DateTime', 'All_Day',
        'Location', 'Property_Key', 'Attendee_Keys', 'Description', 'Calendar_Id', 'Sync_Status'
      ]),
      Tasks: new TabSpec('Tasks', [
        'Task_Key', 'Domain_Code', 'Title', 'Due_Date', 'Status',
        'Assignee_Contact_Key', 'Related_Key', 'Notes'
      ]),

      // Configurable reference & alias tabs
      Ref_Lists: new TabSpec('Ref_Lists', ['List_Name', 'Allowed_Value']),
      Ref_Labels: new TabSpec('Ref_Labels', ['Label_Code', 'Label_Name', 'Description', 'Active']),
      Ref_Label_Aliases: new TabSpec('Ref_Label_Aliases', ['Raw_Label', 'Label_Code', 'Domain_Code', 'Map_To_Membership']),
      Ref_Contact_Types: new TabSpec('Ref_Contact_Types', ['Type_Category', 'Code', 'Label', 'Active']),
      Ref_Type_Aliases: new TabSpec('Ref_Type_Aliases', ['Raw_Type', 'Type_Category', 'Canonical_Code']),
      Ref_Governance_Roles: new TabSpec('Ref_Governance_Roles', ['Role_Category', 'Code', 'Label', 'Active']),
      Ref_Countries: new TabSpec('Ref_Countries', ['Country_Name', 'Country_Code', 'Aliases', 'Active']),
      Ref_States: new TabSpec('Ref_States', ['State_Name', 'State_Code', 'Country_Name', 'Aliases', 'Active']),

      // Read-only views
      View_Directory: new TabSpec('View_Directory', ['Property_Key', 'Address', 'Contact_Name', 'Role_Type', 'Officer_Title', 'Email', 'Phone'], true),
      View_Vendors_AP: new TabSpec('View_Vendors_AP', ['Contact_Key', 'Display_Name', 'Label_Code', 'Email', 'Phone'], true),
    };
  }

  colIndex(headerName) {
    const idx = GOOGLE_CONTACTS_HEADERS.indexOf(headerName);
    if (idx === -1) {
      throw new Error(`Missing header in GOOGLE_CONTACTS_HEADERS: ${headerName}`);
    }
    return idx + 1;
  }

  validateStageHeaders() {
    const sheet = this.ss.getSheetByName('Stage_Google_Contacts');
    if (!sheet) return { ok: false, missing: GOOGLE_CONTACTS_HEADERS.slice() };
    const lastCol = Math.max(sheet.getLastColumn(), 1);
    const actual = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h).trim());
    const required = [
      'First Name', 'Middle Name', 'Last Name', 'Organization Name', 'Notes',
      'Labels', 'E-mail 1 - Label', 'E-mail 1 - Value', 'E-mail 2 - Label', 'E-mail 2 - Value',
      'Phone 1 - Label', 'Phone 1 - Value', 'Phone 2 - Label', 'Phone 2 - Value',
      'Address 1 - Label', 'Address 1 - Street', 'Address 1 - City', 'Address 1 - Region',
      'Address 1 - Postal Code', 'Address 1 - Country',
      'Address 2 - Label', 'Address 2 - Street', 'Address 2 - City', 'Address 2 - Region',
      'Address 2 - Postal Code', 'Address 2 - Country',
    ];
    const missing = required.filter(h => actual.indexOf(h) === -1);
    return { ok: missing.length === 0, missing };
  }

  getOrCreateSheet(spec) {
    let sheet = this.ss.getSheetByName(spec.name);
    if (!sheet) {
      sheet = this.ss.insertSheet(spec.name);
    }
    sheet.getRange(1, 1, 1, spec.headers.length).setValues([spec.headers]).setFontWeight('bold');
    sheet.setFrozenRows(1);
    return sheet;
  }

  ensureRefLists() {
    const sheet = this.getOrCreateSheet(this.specs.Ref_Lists);
    const desiredRows = [
      ['Entry_Permission', 'YES'], ['Entry_Permission', 'NO'], ['Entry_Permission', 'UNSET'],
      ['Proposal_Category', 'PROJECT'], ['Proposal_Category', 'ARC'], ['Proposal_Category', 'POLICY'],
      ['Proposal_Status', 'DRAFT'], ['Proposal_Status', 'PENDING_VOTE'], ['Proposal_Status', 'APPROVED'],
      ['Proposal_Status', 'DEFERRED'], ['Proposal_Status', 'REJECTED'],
      ['Contribution_Type', 'CASH'], ['Contribution_Type', 'LABOR'], ['Contribution_Type', 'IN_KIND'],
      ['Audience_Scope', 'ALL_ACTIVE_OPT_IN'], ['Audience_Scope', 'SPECIFIC_BUILDING'],
      ['Task_Status', 'TODO'], ['Task_Status', 'DOING'], ['Task_Status', 'DONE'],
      ['Contact_Status', 'ACTIVE'], ['Contact_Status', 'INACTIVE'],
    ];

    const lastRow = sheet.getLastRow();
    const existing = new Set();
    if (lastRow > 1) {
      sheet.getRange(2, 1, lastRow - 1, 2).getValues().forEach(([listName, val]) => {
        if (listName && val) existing.add(`${String(listName).trim()}\u0000${String(val).trim()}`);
      });
    }

    const missing = desiredRows.filter(([listName, val]) => !existing.has(`${listName}\u0000${val}`));
    if (missing.length) {
      sheet.getRange(lastRow + 1, 1, missing.length, 2).setValues(missing);
    }
  }

  ensureCoreTabs() {
    Object.values(this.specs).forEach(spec => this.getOrCreateSheet(spec));
  }

  seedIfEmpty(sheetName, rows) {
    const sheet = this.ss.getSheetByName(sheetName);
    if (!sheet || !rows.length) return;
    const lastRow = sheet.getLastRow();
    const lastCol = Math.max(sheet.getLastColumn(), 1);
    if (lastRow > 1) {
      const hasData = sheet
        .getRange(2, 1, lastRow - 1, lastCol)
        .getValues()
        .some(row => row.some(cell => cell !== '' && cell !== false && cell !== null));
      if (hasData) return;
    }
    sheet.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
  }

  seedInitialData() {
    this.seedIfEmpty('Domains', [
      ['HOA', 'Homeowners Association', 'Multi-unit residential governance and operations'],
      ['SMALL_BIZ', 'Small Business', 'General small business entity and workflow management'],
    ]);

    this.seedIfEmpty('Ref_Labels', [
      ['VENDOR', 'Vendor', 'General supplier or contractor', true],
      ['SERVICE_PROVIDER', 'Service Provider', 'Recurring maintenance or utility provider', true],
      ['ACCOUNTS_PAYABLE', 'Accounts Payable', 'Outgoing bills and payment tracking', true],
      ['ACCOUNTS_RECEIVABLE', 'Accounts Receivable', 'Incoming dues, invoices, or receivables', true],
      ['DIRECTORY', 'Directory', 'Included in member/contact directory views', true],
      ['DOMAIN', 'Domain', 'Primary organization or association entity', true],
      ['INACTIVE', 'Inactive', 'Inactive contact or member', true],
    ]);

    this.seedIfEmpty('Ref_Label_Aliases', [
      ['Vendor', 'VENDOR', 'HOA', false],
      ['Service Provider', 'SERVICE_PROVIDER', 'HOA', false],
      ['Accounts Payable', 'ACCOUNTS_PAYABLE', 'HOA', false],
      ['Accounts Receivable', 'ACCOUNTS_RECEIVABLE', 'HOA', false],
      ['Directory', 'DIRECTORY', 'HOA', false],
      ['Domain', 'DOMAIN', 'HOA', false],
      ['Inactive', 'INACTIVE', 'HOA', false],
      ['* myContacts', '', 'HOA', true],
    ]);

    this.seedIfEmpty('Ref_Contact_Types', [
      ['Contact_Type', 'PERSON', 'Person', true],
      ['Contact_Type', 'ORG', 'Organization', true],
      ['Email_Type', 'HOME', 'Home', true],
      ['Email_Type', 'WORK', 'Work', true],
      ['Email_Type', 'HOA', 'HOA', true],
      ['Email_Type', 'OTHER', 'Other', true],
      ['Phone_Type', 'MOBILE', 'Mobile', true],
      ['Phone_Type', 'HOME', 'Home', true],
      ['Phone_Type', 'WORK', 'Work', true],
      ['Phone_Type', 'FAX', 'Fax', true],
      ['Phone_Type', 'OTHER', 'Other', true],
      ['Address_Type', 'HOME', 'Home', true],
      ['Address_Type', 'WORK', 'Work', true],
      ['Address_Type', 'BILLING', 'Billing', true],
      ['Address_Type', 'MAILING', 'Mailing', true],
      ['Address_Type', 'OTHER', 'Other', true],
      ['URL_Type', 'PROFILE', 'Profile', true],
      ['URL_Type', 'WEBSITE', 'Website', true],
      ['URL_Type', 'PORTAL', 'Portal', true],
    ]);

    this.seedIfEmpty('Ref_Type_Aliases', [
      ['home', 'Email_Type', 'HOME'],
      ['work', 'Email_Type', 'WORK'],
      ['mobile', 'Phone_Type', 'MOBILE'],
      ['home', 'Phone_Type', 'HOME'],
      ['work', 'Phone_Type', 'WORK'],
      ['billing', 'Address_Type', 'BILLING'],
      ['home', 'Address_Type', 'HOME'],
      ['work', 'Address_Type', 'WORK'],
    ]);

    this.seedIfEmpty('Ref_Governance_Roles', [
      ['Role_Type', 'OWNER', 'Owner', true],
      ['Role_Type', 'RESIDENT', 'Resident', true],
      ['Role_Type', 'OFFICER', 'Officer', true],
      ['Officer_Title', 'PRESIDENT', 'President', true],
      ['Officer_Title', 'SECRETARY', 'Secretary', true],
      ['Officer_Title', 'TREASURER', 'Treasurer', true],
      ['Officer_Title', 'NONE', 'None', true],
    ]);

    this.seedIfEmpty('Ref_Countries', [
      ['United States', 'US', 'US,USA', true],
      ['Canada', 'CA', 'CA,CAN', true],
      ['Mexico', 'MX', 'MX,MEX', true],
    ]);

    this.seedIfEmpty('Ref_States', [
      ['State', 'MN', 'United States', 'MN,MINN', true],
      ['Wisconsin', 'WI', 'United States', 'WI,WISC', true],
      ['Iowa', 'IA', 'United States', 'IA', true],
      ['North Dakota', 'ND', 'United States', 'ND', true],
      ['South Dakota', 'SD', 'United States', 'SD', true],
    ]);

    this.seedIfEmpty('Contacts', [
      ['author@github.invalid', 'PERSON', 'Author King', 'Author', 'King', '', 'ACTIVE', 'HOA Officer (President)'],
      ['shadybeachCity@invalid.com', 'ORG', 'Homeowners Association', '', '', 'Homeowners Association', 'ACTIVE', 'Association entity'],
      ['disposal@invalid.net', 'ORG', "Disposal Services", '', '', "Disposal Services", 'ACTIVE', 'Waste/disposal vendor'],
    ]);

    this.seedIfEmpty('Properties', [
      ['HOA|1870-SOME-AVE|1870', 'HOA', '1870 Some Ave', 'City', 'State', '12345-6789', 'United States', 'BLDG-A', '1870'],
      ['HOA|1880-SOME-AVE|1880', 'HOA', '1880 Some Ave', 'City', 'State', '12345-6789', 'United States', 'BLDG-A', '1880'],
    ]);

    this.seedIfEmpty('Property_Roles', [
      ['HOA|1870-SOME-AVE|1870', 'author@github.invalid', 'OFFICER', 'PRESIDENT', 'UNSET', '2026-01-01', ''],
    ]);

    this.seedIfEmpty('Contact_Labels', [
      ['author@github.invalid', 'HOA', 'DIRECTORY'],
      ['shadybeachCity@gmail.com', 'HOA', 'DOMAIN'],
      ['disposal@invalid.net', 'HOA', 'VENDOR'],
    ]);

    this.seedIfEmpty('Contact_Emails', [
      ['author@github.invalid', 'author@github.invalid', 'HOME', true, true],
      ['disposal@invalid.net', 'disposal@invalid.net', 'WORK', true, false],
    ]);

    this.seedIfEmpty('Contact_Phones', [
      ['author@github.invalid', '(800) 555-1212', 'MOBILE', true],
      ['disposal@invalid.net', '(800) 555-1212', 'WORK', true],
    ]);

    this.seedIfEmpty('Contact_Addresses', [
      ['author@github.invalid', 'HOA|1870-SOME-AVE|1870', 'HOME', '1870 Some Ave', 'City', 'State', '12345-6789', 'United States', true],
      ['disposal@invalid.net', '', 'BILLING', '5661 152nd St N', 'Hugo', 'State', '12345-6789', 'United States', true],
    ]);

    this.seedIfEmpty('Events', [
      ['SBHOA-BOARD-2026', 'HOA', 'SBHOA Board Meeting', '2026-05-12T18:30:00-05:00', '2026-05-12T19:30:00-05:00', false, '1870 Some Ave', 'HOA|1870-SOME-AVE|1870', 'author@github.invalid', 'Monthly board review', 'primary', 'DRAFT'],
    ]);

    this.seedIfEmpty('Tasks', [
      ['TSK-VENDOR-AUDIT', 'HOA', 'Verify annual disposal contract', '2026-06-01', 'TODO', 'author@github.invalid', 'disposal@invalid.net', 'Confirm billing address and rate'],
    ]);
  }

  applyValidationsAndFormatting() {
    const refSheet = this.ss.getSheetByName('Ref_Lists');
    const lastRefRow = Math.max(refSheet.getLastRow(), 2);
    const listNames = refSheet.getRange(2, 1, lastRefRow - 1, 1).getValues().flat();
    const allowedValues = refSheet.getRange(2, 2, lastRefRow - 1, 1).getValues().flat();

    const applyDropdown = (sheetName, colIndex, listName, allowInvalid = true) => {
      const sheet = this.ss.getSheetByName(sheetName);
      if (!sheet) return;
      const values = listNames
        .map((name, idx) => (name === listName ? allowedValues[idx] : null))
        .filter(Boolean);
      if (!values.length) return;
      const rule = SpreadsheetApp.newDataValidation()
        .requireValueInList(values, true)
        .setAllowInvalid(allowInvalid)
        .build();
      sheet.getRange(2, colIndex, Math.max(sheet.getMaxRows() - 1, 1), 1).setDataValidation(rule);
    };

    const applySoftRangeDropdown = (sheetName, colIndex, targetRangeA1) => {
      const sheet = this.ss.getSheetByName(sheetName);
      const targetRange = this.ss.getRange(targetRangeA1);
      if (!sheet || !targetRange) return;
      const rule = SpreadsheetApp.newDataValidation()
        .requireValueInRange(targetRange, true)
        .setAllowInvalid(true)
        .build();
      sheet.getRange(2, colIndex, Math.max(sheet.getMaxRows() - 1, 1), 1).setDataValidation(rule);
    };

    const applyCategoryDropdown = (sheetName, colIndex, refSheetName, categoryValue, allowInvalid = true) => {
      const sheet = this.ss.getSheetByName(sheetName);
      const refSheet = this.ss.getSheetByName(refSheetName);
      if (!sheet || !refSheet || refSheet.getLastRow() < 2) return;
      const rows = refSheet.getRange(2, 1, refSheet.getLastRow() - 1, 4).getValues();
      const values = rows
        .filter(([cat, code, , active]) => cat === categoryValue && code && active !== false)
        .map(([, code]) => String(code).trim());
      if (!values.length) return;
      const rule = SpreadsheetApp.newDataValidation()
        .requireValueInList(values, true)
        .setAllowInvalid(allowInvalid)
        .build();
      sheet.getRange(2, colIndex, Math.max(sheet.getMaxRows() - 1, 1), 1).setDataValidation(rule);
    };

    const applyCheckbox = (sheetName, colIndex) => {
      const sheet = this.ss.getSheetByName(sheetName);
      if (!sheet) return;
      const rule = SpreadsheetApp.newDataValidation().requireCheckbox().build();
      sheet.getRange(2, colIndex, Math.max(sheet.getMaxRows() - 1, 1), 1).setDataValidation(rule);
    };

    const colLetter = (colIndex) => {
      let temp = colIndex;
      let letter = '';
      while (temp > 0) {
        const rem = (temp - 1) % 26;
        letter = String.fromCharCode(65 + rem) + letter;
        temp = Math.floor((temp - 1) / 26);
      }
      return letter;
    };

    const upsertRules = (sheetName, newRules, predicateFn) => {
      const sheet = this.ss.getSheetByName(sheetName);
      if (!sheet) return;
      const kept = sheet.getConditionalFormatRules().filter(existing => !predicateFn(existing));
      sheet.setConditionalFormatRules(kept.concat(newRules));
    };

    const isCustomFormulaPrefix = (existing, prefix) => {
      const cond = existing.getBooleanCondition();
      if (!cond || cond.getCriteriaType() !== SpreadsheetApp.BooleanCriteria.CUSTOM_FORMULA) return false;
      const values = cond.getCriteriaValues();
      return values.length > 0 && String(values[0]).indexOf(prefix) === 0;
    };

    // Workflow & status enums
    applyDropdown('Contacts', 7, 'Contact_Status', true);
    applyDropdown('Property_Roles', 5, 'Entry_Permission', true);
    applyDropdown('Proposals', 4, 'Proposal_Category', true);
    applyDropdown('Proposals', 10, 'Proposal_Status', true);
    applyDropdown('Proposal_Contributors', 3, 'Contribution_Type', true);
    applyDropdown('Comms_Templates', 4, 'Audience_Scope', true);
    applyDropdown('Tasks', 5, 'Task_Status', true);

    // Reference-tab dropdowns (soft for import ergonomics)
    applyCategoryDropdown('Contacts', 2, 'Ref_Contact_Types', 'Contact_Type', true);
    applyCategoryDropdown('Contact_Emails', 3, 'Ref_Contact_Types', 'Email_Type', true);
    applyCategoryDropdown('Contact_Phones', 3, 'Ref_Contact_Types', 'Phone_Type', true);
    applyCategoryDropdown('Contact_Addresses', 3, 'Ref_Contact_Types', 'Address_Type', true);
    applyCategoryDropdown('Contact_URLs', 2, 'Ref_Contact_Types', 'URL_Type', true);
    applyCategoryDropdown('Property_Roles', 3, 'Ref_Governance_Roles', 'Role_Type', true);
    applyCategoryDropdown('Property_Roles', 4, 'Ref_Governance_Roles', 'Officer_Title', true);

    // Soft natural-key & reference lookups
    applySoftRangeDropdown('Properties', 2, 'Domains!A2:A');
    applySoftRangeDropdown('Properties', 5, 'Ref_States!A2:A');
    applySoftRangeDropdown('Properties', 7, 'Ref_Countries!A2:A');
    applySoftRangeDropdown('Ref_States', 3, 'Ref_Countries!A2:A');
    applySoftRangeDropdown('Contact_Labels', 2, 'Domains!A2:A');
    applySoftRangeDropdown('Contact_Labels', 3, 'Ref_Labels!A2:A');
    applySoftRangeDropdown('Contact_Emails', 1, 'Contacts!A2:A');
    applySoftRangeDropdown('Contact_Phones', 1, 'Contacts!A2:A');
    applySoftRangeDropdown('Contact_Addresses', 1, 'Contacts!A2:A');
    applySoftRangeDropdown('Contact_Addresses', 2, 'Properties!A2:A');
    applySoftRangeDropdown('Contact_Addresses', 6, 'Ref_States!A2:A');
    applySoftRangeDropdown('Contact_Addresses', 8, 'Ref_Countries!A2:A');
    applySoftRangeDropdown('Contact_URLs', 1, 'Contacts!A2:A');
    applySoftRangeDropdown('Contact_Memberships', 1, 'Contacts!A2:A');
    applySoftRangeDropdown('Property_Roles', 1, 'Properties!A2:A');
    applySoftRangeDropdown('Property_Roles', 2, 'Contacts!A2:A');
    applySoftRangeDropdown('Events', 2, 'Domains!A2:A');
    applySoftRangeDropdown('Events', 8, 'Properties!A2:A');
    applySoftRangeDropdown('Tasks', 2, 'Domains!A2:A');
    applySoftRangeDropdown('Tasks', 6, 'Contacts!A2:A');

    // Checkboxes (aligned with Aliases columns added to Ref_Countries / Ref_States)
    applyCheckbox('Ref_Countries', 4);
    applyCheckbox('Ref_States', 5);
    applyCheckbox('Ref_Labels', 4);
    applyCheckbox('Ref_Label_Aliases', 4);
    applyCheckbox('Ref_Contact_Types', 4);
    applyCheckbox('Ref_Governance_Roles', 4);
    applyCheckbox('Contact_Emails', 4);
    applyCheckbox('Contact_Emails', 5);
    applyCheckbox('Contact_Phones', 4);
    applyCheckbox('Contact_Addresses', 9);
    applyCheckbox('Comms_Templates', 7);
    applyCheckbox('Events', 6);

    // Duplicate natural-key highlighting on primary entity tabs
    ['Contacts', 'Properties', 'Proposals', 'Events', 'Tasks'].forEach(sheetName => {
      const sheet = this.ss.getSheetByName(sheetName);
      if (!sheet) return;
      const lastRow = Math.max(sheet.getMaxRows(), 2);
      const range = sheet.getRange(`A2:A${lastRow}`);
      const rule = SpreadsheetApp.newConditionalFormatRule()
        .whenFormulaSatisfied('=AND(A2<>"",COUNTIF($A$2:$A,A2)>1)')
        .setBackground(SEVERITY_COLORS.DUPLICATE_KEY)
        .setRanges([range])
        .build();
      upsertRules(sheetName, [rule], ex => isCustomFormulaPrefix(ex, '=AND(A2<>"",COUNTIF($A$2:$A,A2)>1)'));
    });

    // Duplicate primary warning on child contact tables
    [
      { sheet: 'Contact_Emails', keyCol: 1, primaryCol: 4 },
      { sheet: 'Contact_Phones', keyCol: 1, primaryCol: 4 },
      { sheet: 'Contact_Addresses', keyCol: 1, primaryCol: 9 },
    ].forEach(chk => {
      const sheet = this.ss.getSheetByName(chk.sheet);
      if (!sheet) return;
      const lastRow = Math.max(sheet.getMaxRows(), 2);
      const kCol = colLetter(chk.keyCol);
      const pCol = colLetter(chk.primaryCol);
      const formula = `=AND(${pCol}2=TRUE,COUNTIFS($${kCol}$2:$${kCol},${kCol}2,$${pCol}$2:$${pCol},TRUE)>1)`;
      const rule = SpreadsheetApp.newConditionalFormatRule()
        .whenFormulaSatisfied(formula)
        .setBackground(SEVERITY_COLORS.DUPLICATE_PRIMARY)
        .setRanges([sheet.getRange(`${pCol}2:${pCol}${lastRow}`)])
        .build();
      upsertRules(
        chk.sheet,
        [rule],
        ex => isCustomFormulaPrefix(ex, '=AND(') && String(ex.getBooleanCondition().getCriteriaValues()[0]).indexOf('COUNTIFS(') > -1
      );
    });
  }

  rebuildImportFormulas() {
    const c = {
      first: this.colIndex('First Name'),
      middle: this.colIndex('Middle Name'),
      last: this.colIndex('Last Name'),
      org: this.colIndex('Organization Name'),
      notes: this.colIndex('Notes'),
      labels: this.colIndex('Labels'),
      em1L: this.colIndex('E-mail 1 - Label'),
      em1V: this.colIndex('E-mail 1 - Value'),
      em2L: this.colIndex('E-mail 2 - Label'),
      em2V: this.colIndex('E-mail 2 - Value'),
      ph1L: this.colIndex('Phone 1 - Label'),
      ph1V: this.colIndex('Phone 1 - Value'),
      ph2L: this.colIndex('Phone 2 - Label'),
      ph2V: this.colIndex('Phone 2 - Value'),
      ph3L: this.colIndex('Phone 3 - Label'),
      ph3V: this.colIndex('Phone 3 - Value'),
      ph4L: this.colIndex('Phone 4 - Label'),
      ph4V: this.colIndex('Phone 4 - Value'),
      ph5L: this.colIndex('Phone 5 - Label'),
      ph5V: this.colIndex('Phone 5 - Value'),
      ph6L: this.colIndex('Phone 6 - Label'),
      ph6V: this.colIndex('Phone 6 - Value'),
      a1L: this.colIndex('Address 1 - Label'),
      a1S: this.colIndex('Address 1 - Street'),
      a1C: this.colIndex('Address 1 - City'),
      a1R: this.colIndex('Address 1 - Region'),
      a1P: this.colIndex('Address 1 - Postal Code'),
      a1Co: this.colIndex('Address 1 - Country'),
      a2L: this.colIndex('Address 2 - Label'),
      a2S: this.colIndex('Address 2 - Street'),
      a2C: this.colIndex('Address 2 - City'),
      a2R: this.colIndex('Address 2 - Region'),
      a2P: this.colIndex('Address 2 - Postal Code'),
      a2Co: this.colIndex('Address 2 - Country'),
    };

    const colMapBindings =
      'hdrRow,Stage_Google_Contacts!$1:$1,' +
      `iFirst,IFERROR(MATCH("First Name",hdrRow,0),${c.first}),` +
      `iMiddle,IFERROR(MATCH("Middle Name",hdrRow,0),${c.middle}),` +
      `iLast,IFERROR(MATCH("Last Name",hdrRow,0),${c.last}),` +
      `iOrg,IFERROR(MATCH("Organization Name",hdrRow,0),${c.org}),` +
      `iNotes,IFERROR(MATCH("Notes",hdrRow,0),${c.notes}),` +
      `iLabels,IFERROR(MATCH("Labels",hdrRow,0),${c.labels}),` +
      `iEm1L,IFERROR(MATCH("E-mail 1 - Label",hdrRow,0),${c.em1L}),` +
      `iEm1V,IFERROR(MATCH("E-mail 1 - Value",hdrRow,0),${c.em1V}),` +
      `iEm2L,IFERROR(MATCH("E-mail 2 - Label",hdrRow,0),${c.em2L}),` +
      `iEm2V,IFERROR(MATCH("E-mail 2 - Value",hdrRow,0),${c.em2V}),` +
      `iPh1V,IFERROR(MATCH("Phone 1 - Value",hdrRow,0),${c.ph1V}),`;

    const rowKeyExpr =
      'LET(' +
      'em,LOWER(TRIM(INDEX(r,1,iEm1V))),' +
      'org,TRIM(INDEX(r,1,iOrg)),' +
      'p,TRIM(JOIN(" ",INDEX(r,1,iFirst),INDEX(r,1,iMiddle),INDEX(r,1,iLast))),' +
      'd,IF(p<>"",p,org),' +
      's,REGEXREPLACE(REGEXREPLACE(LOWER(TRIM(d)),"[^a-z0-9]+","-"),"^-|-$",""),' +
      'ph,REGEXREPLACE(TO_TEXT(INDEX(r,1,iPh1V)),"[^0-9]",""),' +
      'IF(em<>"",em,IF(s<>"",s&IF(ph<>"","|"&ph,""),""))' +
      ')';

    const rowIsHeaderExpr =
      '(LOWER(TRIM(INDEX(r,1,iFirst)))="first name")*(LOWER(TRIM(INDEX(r,1,iEm1V)))="e-mail 1 - value")';

    // 1. Import_Contacts_Ready
    const contactsReady = this.getOrCreateSheet(this.specs.Import_Contacts_Ready);
    contactsReady.getRange('A2').clearContent();
    contactsReady.getRange('A2').setFormula(
      '=IFERROR(LET(' +
      colMapBindings +
      'src,Stage_Google_Contacts!A2:BM,' +
      'rows,BYROW(src,LAMBDA(r,LET(' +
      `hdr,${rowIsHeaderExpr},` +
      'p,TRIM(JOIN(" ",INDEX(r,1,iFirst),INDEX(r,1,iMiddle),INDEX(r,1,iLast))),' +
      'org,TRIM(INDEX(r,1,iOrg)),' +
      'disp,IF(p<>"",p,org),' +
      `k,${rowKeyExpr},` +
      'ctype,IF(p<>"","PERSON","ORG"),' +
      'lbls,LOWER(INDEX(r,1,iLabels)),' +
      'status,IF(REGEXMATCH(lbls,"(^|\\s*:::\\s*)inactive(\\s*:::\\s*|$)"),"INACTIVE","ACTIVE"),' +
      'dom,IF(disp="","","HOA"),' +
      'notes,INDEX(r,1,iNotes),' +
      'IF(hdr+(k=""),{"","","","","",""},HSTACK(k,ctype,disp,status,dom,notes))' +
      '))),' +
      'FILTER(rows,INDEX(rows,,1)<>"")' +
      '),"")'
    );

    // 2. Import_Emails_Ready
    const emailsReady = this.getOrCreateSheet(this.specs.Import_Emails_Ready);
    emailsReady.getRange('A2').clearContent();
    emailsReady.getRange('A2').setFormula(
      '=IFERROR(LET(' +
      colMapBindings +
      'src,Stage_Google_Contacts!A2:BM,' +
      `notHdr,BYROW(src,LAMBDA(r,NOT(${rowIsHeaderExpr}))),` +
      `keys,BYROW(src,LAMBDA(r,${rowKeyExpr})),` +
      'activeStatus,BYROW(src,LAMBDA(r,IF(REGEXMATCH(LOWER(INDEX(r,1,iLabels)),"(^|\\s*:::\\s*)inactive(\\s*:::\\s*|$)"),FALSE,TRUE))),' +
      'emailOne,INDEX(src,,iEm1V),labelOne,INDEX(src,,iEm1L),' +
      'emailTwo,INDEX(src,,iEm2V),labelTwo,INDEX(src,,iEm2L),' +
      'keepOne,BYROW(HSTACK(notHdr,keys,emailOne),LAMBDA(x,AND(INDEX(x,1,1),INDEX(x,1,2)<>"",TRIM(INDEX(x,1,3))<>""))),' +
      'keepTwo,BYROW(HSTACK(notHdr,keys,emailTwo),LAMBDA(x,AND(INDEX(x,1,1),INDEX(x,1,2)<>"",TRIM(INDEX(x,1,3))<>""))),' +
      'rowsOne,BYROW(HSTACK(keepOne,keys,emailOne,labelOne,activeStatus),LAMBDA(x,IF(INDEX(x,1,1),HSTACK(INDEX(x,1,2),INDEX(x,1,3),INDEX(x,1,4),TRUE,INDEX(x,1,5)),{"","","","",""}))),' +
      'rowsTwo,BYROW(HSTACK(keepTwo,keys,emailTwo,labelTwo,activeStatus),LAMBDA(x,IF(INDEX(x,1,1),HSTACK(INDEX(x,1,2),INDEX(x,1,3),INDEX(x,1,4),FALSE,INDEX(x,1,5)),{"","","","",""}))),' +
      'combined,VSTACK(rowsOne,rowsTwo),' +
      'FILTER(combined,INDEX(combined,,2)<>"")' +
      '),"")'
    );

    // 3. Import_Phones_Ready
    const phonesReady = this.getOrCreateSheet(this.specs.Import_Phones_Ready);
    phonesReady.getRange('A2').clearContent();
    phonesReady.getRange('A2').setFormula(
      '=IFERROR(LET(' +
      colMapBindings +
      `iPh1L,IFERROR(MATCH("Phone 1 - Label",hdrRow,0),${c.ph1L}),` +
      `iPh2L,IFERROR(MATCH("Phone 2 - Label",hdrRow,0),${c.ph2L}),iPh2V,IFERROR(MATCH("Phone 2 - Value",hdrRow,0),${c.ph2V}),` +
      `iPh3L,IFERROR(MATCH("Phone 3 - Label",hdrRow,0),${c.ph3L}),iPh3V,IFERROR(MATCH("Phone 3 - Value",hdrRow,0),${c.ph3V}),` +
      `iPh4L,IFERROR(MATCH("Phone 4 - Label",hdrRow,0),${c.ph4L}),iPh4V,IFERROR(MATCH("Phone 4 - Value",hdrRow,0),${c.ph4V}),` +
      `iPh5L,IFERROR(MATCH("Phone 5 - Label",hdrRow,0),${c.ph5L}),iPh5V,IFERROR(MATCH("Phone 5 - Value",hdrRow,0),${c.ph5V}),` +
      `iPh6L,IFERROR(MATCH("Phone 6 - Label",hdrRow,0),${c.ph6L}),iPh6V,IFERROR(MATCH("Phone 6 - Value",hdrRow,0),${c.ph6V}),` +
      'src,Stage_Google_Contacts!A2:BM,' +
      `notHdr,BYROW(src,LAMBDA(r,NOT(${rowIsHeaderExpr}))),` +
      `keys,BYROW(src,LAMBDA(r,${rowKeyExpr})),` +
      'slotFn,LAMBDA(pCol,tCol,isPrim,LET(' +
      'pVal,INDEX(src,,pCol),tVal,INDEX(src,,tCol),' +
      'keep,BYROW(HSTACK(notHdr,keys,pVal),LAMBDA(x,AND(INDEX(x,1,1),INDEX(x,1,2)<>"",TRIM(INDEX(x,1,3))<>""))),' +
      'BYROW(HSTACK(keep,keys,pVal,tVal),LAMBDA(x,IF(INDEX(x,1,1),HSTACK(INDEX(x,1,2),INDEX(x,1,3),INDEX(x,1,4),isPrim),{"","","",""})))' +
      ')),' +
      'combined,VSTACK(' +
      'slotFn(iPh1V,iPh1L,TRUE),' +
      'slotFn(iPh2V,iPh2L,FALSE),' +
      'slotFn(iPh3V,iPh3L,FALSE),' +
      'slotFn(iPh4V,iPh4L,FALSE),' +
      'slotFn(iPh5V,iPh5L,FALSE),' +
      'slotFn(iPh6V,iPh6L,FALSE)' +
      '),' +
      'FILTER(combined,INDEX(combined,,2)<>"")' +
      '),"")'
    );

    // 4. Import_Addresses_Ready
    const addrsReady = this.getOrCreateSheet(this.specs.Import_Addresses_Ready);
    addrsReady.getRange('A2').clearContent();
    addrsReady.getRange('A2').setFormula(
      '=IFERROR(LET(' +
      colMapBindings +
      `iA1L,IFERROR(MATCH("Address 1 - Label",hdrRow,0),${c.a1L}),iA1S,IFERROR(MATCH("Address 1 - Street",hdrRow,0),${c.a1S}),iA1C,IFERROR(MATCH("Address 1 - City",hdrRow,0),${c.a1C}),iA1R,IFERROR(MATCH("Address 1 - Region",hdrRow,0),${c.a1R}),iA1P,IFERROR(MATCH("Address 1 - Postal Code",hdrRow,0),${c.a1P}),iA1Co,IFERROR(MATCH("Address 1 - Country",hdrRow,0),${c.a1Co}),` +
      `iA2L,IFERROR(MATCH("Address 2 - Label",hdrRow,0),${c.a2L}),iA2S,IFERROR(MATCH("Address 2 - Street",hdrRow,0),${c.a2S}),iA2C,IFERROR(MATCH("Address 2 - City",hdrRow,0),${c.a2C}),iA2R,IFERROR(MATCH("Address 2 - Region",hdrRow,0),${c.a2R}),iA2P,IFERROR(MATCH("Address 2 - Postal Code",hdrRow,0),${c.a2P}),iA2Co,IFERROR(MATCH("Address 2 - Country",hdrRow,0),${c.a2Co}),` +
      'src,Stage_Google_Contacts!A2:BM,' +
      `notHdr,BYROW(src,LAMBDA(r,NOT(${rowIsHeaderExpr}))),` +
      `keys,BYROW(src,LAMBDA(r,${rowKeyExpr})),` +
      'stCodes,Ref_States!B2:B,stNames,Ref_States!A2:A,stAliases,Ref_States!D2:D,' +
      'ctCodes,Ref_Countries!B2:B,ctNames,Ref_Countries!A2:A,ctAliases,Ref_Countries!C2:C,' +
      'normState,LAMBDA(v,LET(tv,TRIM(v),uv,UPPER(tv),IF(tv="","",IFERROR(INDEX(stNames,MATCH(uv,ARRAYFORMULA(UPPER(TRIM(stCodes))),0)),IFERROR(INDEX(stNames,MATCH(TRUE,ARRAYFORMULA(ISNUMBER(SEARCH(uv,UPPER(TRIM(stAliases))))),0)),tv))))),' +
      'normCountry,LAMBDA(v,LET(tv,TRIM(v),uv,UPPER(tv),IF(tv="","",IFERROR(INDEX(ctNames,MATCH(uv,ARRAYFORMULA(UPPER(TRIM(ctCodes))),0)),IFERROR(INDEX(ctNames,MATCH(TRUE,ARRAYFORMULA(ISNUMBER(SEARCH(uv,UPPER(TRIM(ctAliases))))),0)),tv))))),' +
      'addrFn,LAMBDA(tCol,sCol,cCol,rCol,pCol,coCol,isPrim,LET(' +
      'tVal,INDEX(src,,tCol),sVal,INDEX(src,,sCol),cVal,INDEX(src,,cCol),' +
      'rVal,MAP(INDEX(src,,rCol),normState),pVal,INDEX(src,,pCol),coVal,MAP(INDEX(src,,coCol),normCountry),' +
      'keep,BYROW(HSTACK(notHdr,keys,sVal,cVal,coVal),LAMBDA(x,AND(INDEX(x,1,1),INDEX(x,1,2)<>"",OR(TRIM(INDEX(x,1,3))<>"",TRIM(INDEX(x,1,4))<>"",TRIM(INDEX(x,1,5))<>"")))),' +
      'BYROW(HSTACK(keep,keys,tVal,sVal,cVal,rVal,pVal,coVal),LAMBDA(x,IF(INDEX(x,1,1),HSTACK(INDEX(x,1,2),INDEX(x,1,3),INDEX(x,1,4),INDEX(x,1,5),INDEX(x,1,6),INDEX(x,1,7),INDEX(x,1,8),isPrim),{"","","","","","","",""})))' +
      ')),' +
      'combined,VSTACK(' +
      'addrFn(iA1L,iA1S,iA1C,iA1R,iA1P,iA1Co,TRUE),' +
      'addrFn(iA2L,iA2S,iA2C,iA2R,iA2P,iA2Co,FALSE)' +
      '),' +
      'FILTER(combined,(INDEX(combined,,1)<>"")*((TRIM(INDEX(combined,,3))<>"")+(TRIM(INDEX(combined,,4))<>"")+(TRIM(INDEX(combined,,6))<>"")+(TRIM(INDEX(combined,,7))<>"")))' +
      '),"")'
    );

    // 5. Import_Labels_Ready
    const labelsReady = this.getOrCreateSheet(this.specs.Import_Labels_Ready);
    labelsReady.getRange('A2').clearContent();
    labelsReady.getRange('A2').setFormula(
      '=IFERROR(LET(' +
      colMapBindings +
      'src,Stage_Google_Contacts!A2:BM,' +
      'aliasRaw,Ref_Label_Aliases!A2:A,' +
      'aliasCode,Ref_Label_Aliases!B2:B,' +
      'rawRows,REDUCE({"","",""},SEQUENCE(ROWS(src)),LAMBDA(acc,i,LET(' +
      'r,INDEX(src,i,0),' +
      `hdr,${rowIsHeaderExpr},` +
      'lblText,TRIM(INDEX(src,i,iLabels)),' +
      `k,${rowKeyExpr},` +
      'parts,IF(lblText="",{},TRIM(SPLIT(REGEXREPLACE(lblText,"\\s*:::\\s*","|"),"|"))),' +
      'IF(hdr+(COUNTA(parts)=0)+(k="")>0,acc,VSTACK(acc,HSTACK(IF(SEQUENCE(COLUMNS(parts)),k),IF(SEQUENCE(COLUMNS(parts)),"HOA"),TRANSPOSE(parts))))' +
      '))),' +
      'clean,FILTER(rawRows,(INDEX(rawRows,,1)<>"")*(INDEX(rawRows,,3)<>"")),' +
      'mapped,MAP(INDEX(clean,,3),LAMBDA(l,IFERROR(INDEX(aliasCode,MATCH(LOWER(TRIM(l)),ARRAYFORMULA(LOWER(TRIM(aliasRaw))),0)),""))),' +
      'HSTACK(clean,mapped)' +
      '),"")'
    );
  }

  auditUnmappedLabels() {
    const sheet = this.ss.getSheetByName('Import_Labels_Ready');
    if (!sheet || sheet.getLastRow() < 2) {
      this.ss.toast('No rows in Import_Labels_Ready to audit.', 'HOA Schema', 4);
      return;
    }

    const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 4).getValues();
    const unmapped = new Map();
    const roleLike = new Set(['president', 'secretary', 'treasurer', 'owner', 'resident', 'officer']);

    rows.forEach(([contactKey, , rawLabel, mappedCode]) => {
      const raw = String(rawLabel || '').trim();
      const mapped = String(mappedCode || '').trim();
      if (!raw || mapped) return;
      const entry = unmapped.get(raw) || { count: 0, sampleKey: String(contactKey || '').trim() };
      entry.count += 1;
      unmapped.set(raw, entry);
    });

    if (!unmapped.size) {
      this.ss.toast('All imported labels mapped cleanly.', 'HOA Schema', 5);
      return;
    }

    const summary = Array.from(unmapped.entries())
      .map(([raw, info]) => {
        const hint = roleLike.has(raw.toLowerCase()) ? ' [check Property_Roles]' : '';
        return `${raw} (${info.count})${hint}`;
      })
      .join('; ');

    SpreadsheetApp.getUi().alert(
      'Unmapped Labels Audit',
      `Found ${unmapped.size} unmapped raw label(s) in Import_Labels_Ready:\n\n${summary}`,
      SpreadsheetApp.getUi().ButtonSet.OK
    );
  }

  rebuildViews() {
    const dirSheet = this.getOrCreateSheet(this.specs.View_Directory);
    dirSheet.getRange('A2').clearContent();
    dirSheet.getRange('A2').setFormula(
      '=IFERROR(LET(' +
      'pIds, Property_Roles!A2:A, ' +
      'cKeys, Property_Roles!B2:B, ' +
      'keep, pIds<>"", ' +
      'fp, FILTER(pIds, keep), fc, FILTER(cKeys, keep), ' +
      'addrs, XLOOKUP(fp, Properties!A2:A, Properties!C2:C, ""), ' +
      'names, XLOOKUP(fc, Contacts!A2:A, Contacts!C2:C, ""), ' +
      'emails, XLOOKUP(fc, Contact_Emails!A2:A, Contact_Emails!B2:B, ""), ' +
      'phones, XLOOKUP(fc, Contact_Phones!A2:A, Contact_Phones!B2:B, ""), ' +
      'HSTACK(fp, addrs, names, FILTER(Property_Roles!C2:C, keep), FILTER(Property_Roles!D2:D, keep), emails, phones)' +
      '),"")'
    );

    const apSheet = this.getOrCreateSheet(this.specs.View_Vendors_AP);
    apSheet.getRange('A2').clearContent();
    apSheet.getRange('A2').setFormula(
      '=IFERROR(LET(' +
      'cKeys, Contact_Labels!A2:A, ' +
      'lbls, Contact_Labels!C2:C, ' +
      'keep, (cKeys<>"")*REGEXMATCH(TO_TEXT(lbls),"VENDOR|ACCOUNTS_PAYABLE|SERVICE_PROVIDER"), ' +
      'fc, FILTER(cKeys, keep), fl, FILTER(lbls, keep), ' +
      'names, XLOOKUP(fc, Contacts!A2:A, Contacts!C2:C, ""), ' +
      'emails, XLOOKUP(fc, Contact_Emails!A2:A, Contact_Emails!B2:B, ""), ' +
      'phones, XLOOKUP(fc, Contact_Phones!A2:A, Contact_Phones!B2:B, ""), ' +
      'HSTACK(fc, names, fl, emails, phones)' +
      '),"")'
    );
  }
}