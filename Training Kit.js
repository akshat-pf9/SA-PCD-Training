/**
 * PCD Enablement Program – Customer Training Kit setup (standalone Apps Script)
 *
 * Fill in the three settings below, then run createTrainingKit.
 * The script:
 *   1. Copies every slide deck from SOURCE_FOLDER into DESTINATION_FOLDER,
 *      renamed "<Customer> – <original deck name>"
 *   2. Copies the master feedback form into DESTINATION_FOLDER (keeping its
 *      header image, theme and description), titles it with the customer name,
 *      and fills it with the standard questions and the topics listed in
 *      CURRICULUM below
 *   3. Creates a responses sheet for the new form in the same folder
 *
 * The master form and the template decks are never modified.
 * To change the topics, edit CURRICULUM. Links can be full URLs or bare IDs.
 *
 * Three functions are meant to be run by hand from the editor:
 *   previewTrainingKit  – read-only. Checks the settings and logs exactly what
 *                         would be created. Nothing is written to Drive.
 *   createTrainingKit   – builds the kit.
 *   dumpMasterForm      – read-only. Prints every question in the master form
 *                         to the Execution log, to compare against what this
 *                         script builds.
 *
 * See README.md for setup, permissions and troubleshooting.
 */

// ===================== SETTINGS – change these each time =====================
const CUSTOMER_NAME      = 'ComputerTalk';
const SOURCE_FOLDER      = 'PASTE_TEMPLATE_DECKS_FOLDER_LINK_HERE';
const DESTINATION_FOLDER = 'PASTE_CUSTOMER_FOLDER_LINK_HERE';

// ===================== Set once =====================
const MASTER_FORM = 'https://docs.google.com/forms/d/1epEoa0-vmNXUYxt4ZGHCmiysfKW5tLS5nKj_JPXwXVQ/edit';
const NAME_SEPARATOR = ' – ';        // between customer and deck name
const FORM_NAME_SEPARATOR = ' ';     // between customer and the master form's title
const CREATE_RESPONSE_SHEET = true;
const FAIL_IF_NAMES_EXIST = true;    // refuse to run if the kit is already in the folder
const RATING_COLUMNS = ['Poor', 'Fair', 'Good', 'Very good', 'Excellent'];
const ROLES = [
  'Infrastructure / Cloud Admin',
  'Network Engineer',
  'Storage Engineer',
  'DevOps / Platform Engineer',
  'Manager / Architect',
];

// ===================== Standard curriculum (Recap and Q&A rows left out) =====================
const CURRICULUM = [
  {
    day: 'Day 1 – Foundations and Platform Setup',
    modules: [
      { name: 'PCD Concepts', topics: [
        'What is PCD?',
        'Deployment options',
        'PCD architecture',
        'Key terms',
        'Multi-tenancy',
      ]},
      { name: 'Identity and Access', topics: [
        'Core concepts (domains, tenants, users)',
        'Granular RBAC and policy engine (tenant / domain / service-provider scopes)',
        'Permissions',
        'Tenant setup and quotas',
      ]},
      { name: 'Host Preparation and Onboarding', topics: [
        'Host prerequisites',
        'Supported block storage and drivers',
        'Network connectivity requirements',
        'Host onboarding process',
        'Host Management Console',
        'Best practices',
        'Storage backend validation',
        'Host onboarding and storage backend troubleshooting',
      ]},
      { name: 'Cluster Design', topics: [
        'Blueprints and resource management',
        'Host roles (Hypervisor, Image Library, Storage)',
        'Storage and networking overview',
        'Aggregates and clusters',
      ]},
    ],
  },
  {
    day: 'Day 2 – Running Workloads',
    modules: [
      { name: 'Image Library', topics: [
        'Image Library (Glance) overview and architecture',
        'Importing and managing images',
      ]},
      { name: 'Compute and Virtual Machines', topics: [
        'Compute (Nova) overview and architecture',
        'Virtual machines: core concepts and flavors',
        'VM creation options',
        'VM provisioning via CLI',
        'Additional VM operations (snapshots, cloning, resize)',
        'VM console',
        'Host clusters, VM placement, affinity and anti-affinity',
        'Deleting a VM with its volumes and ports',
        'vTPM VMs and live migration',
        'Operational issues and mitigation',
      ]},
      { name: 'Block Storage', topics: [
        'Ephemeral vs block storage',
        'Volumes and volume types',
        'Volume backends and configuration',
        'Volume lifecycle and operations',
        'Operational issues and mitigation',
      ]},
    ],
  },
  {
    day: 'Day 3 – Networking, Resilience and Automation',
    modules: [
      { name: 'Networking', topics: [
        'PCD Neutron OVN implementation',
        'PCD networking essentials',
        'PCD host network topology',
        'Types of communication and traffic flow',
        'Public networks, subnets and allocation pools',
        'Physical network creation',
        'Tenant networks, routers and security groups',
        'Operational issues and mitigation',
      ]},
      { name: 'Resilience', topics: [
        'VM High Availability (VMHA) and Dynamic Resource Rebalancing (DRR)',
        'Stretched clusters and site failure recovery',
      ]},
      { name: 'Automation', topics: [
        'Ansible integration with PCD',
        'API access, CLI and application credentials',
      ]},
    ],
  },
];
// =============================================================================


// ===================== Entry points =====================

/**
 * Read-only. Validates the settings and logs what createTrainingKit would
 * produce. Touches nothing in Drive. Run this first.
 */
function previewTrainingKit(overrides) {
  const cfg = settings_(overrides);
  const plan = planKit_(cfg);

  Logger.log('PREVIEW ONLY – nothing has been created.');
  Logger.log('Customer: ' + cfg.customerName);
  Logger.log('From: ' + plan.source.getName());
  Logger.log('Into: ' + plan.dest.getName() + ' (' + plan.dest.getUrl() + ')');
  plan.deckNames.forEach(n => Logger.log('Would copy deck: ' + n));
  Logger.log('Would create form: ' + plan.formTitle);
  if (cfg.createResponseSheet) Logger.log('Would create sheet: ' + plan.sheetTitle);
  Logger.log(countItems_(cfg) + ' form items (questions, page breaks and headers) across ' + (cfg.curriculum.length + 3) + ' pages.');
  return plan;
}

/**
 * Builds the kit. Pass no arguments when running from the editor; the
 * overrides object exists so the test suite can drive this with its own
 * settings without editing the constants above.
 */
function createTrainingKit(overrides) {
  const cfg = settings_(overrides);

  // Check everything first, so a mistake never leaves a half-built kit.
  const plan = planKit_(cfg);

  // 1. Copy the decks
  const copiedDecks = plan.decks.map((f, i) => f.makeCopy(plan.deckNames[i], plan.dest));

  // 2. Copy the master form (keeps header image, theme, description) and rebuild its questions
  const form = FormApp.openById(plan.masterFile.makeCopy(plan.formTitle, plan.dest).getId());
  form.setTitle(plan.formTitle);
  clearItems_(form);
  buildQuestions_(form, cfg);

  // 3. Responses sheet next to the form
  let responsesUrl = '';
  if (cfg.createResponseSheet) {
    const rs = SpreadsheetApp.create(plan.sheetTitle);
    form.setDestination(FormApp.DestinationType.SPREADSHEET, rs.getId());
    SpreadsheetApp.flush();
    DriveApp.getFileById(rs.getId()).moveTo(plan.dest);
    removeEmptyDefaultSheet_(rs.getId());
    responsesUrl = rs.getUrl();
  }

  Logger.log('Kit created for ' + cfg.customerName);
  Logger.log('Destination folder: ' + plan.dest.getUrl());
  copiedDecks.forEach(d => Logger.log('Deck: ' + d.getName()));
  Logger.log('Feedback form (share with attendees): ' + form.getPublishedUrl());
  Logger.log('Feedback form (edit): ' + form.getEditUrl());
  if (responsesUrl) Logger.log('Responses sheet: ' + responsesUrl);

  return { decks: copiedDecks, form: form, responsesUrl: responsesUrl, folder: plan.dest };
}

/** Read-only. Prints every item of the master form to the Execution log. */
function dumpMasterForm(overrides) {
  const cfg = settings_(overrides);
  const form = FormApp.openById(idFrom_(cfg.masterForm, 'MASTER_FORM'));
  const lines = ['Title: ' + form.getTitle()];
  form.getItems().forEach((item, i) => {
    let line = (i + 1) + '. [' + item.getType() + '] ' + item.getTitle();
    const t = item.getType();
    if (t === FormApp.ItemType.MULTIPLE_CHOICE) line += ' | ' + item.asMultipleChoiceItem().getChoices().map(c => c.getValue()).join(' / ');
    if (t === FormApp.ItemType.CHECKBOX) line += ' | ' + item.asCheckboxItem().getChoices().map(c => c.getValue()).join(' / ');
    if (t === FormApp.ItemType.GRID) line += ' | rows: ' + item.asGridItem().getRows().join(' / ');
    if (t === FormApp.ItemType.SCALE) line += ' | ' + item.asScaleItem().getLowerBound() + '-' + item.asScaleItem().getUpperBound();
    lines.push(line);
  });
  lines.forEach(l => Logger.log(l));
  return lines;
}


// ===================== Internals =====================

/** The settings above, with optional overrides applied (used by the tests). */
function settings_(overrides) {
  const cfg = {
    customerName: CUSTOMER_NAME,
    sourceFolder: SOURCE_FOLDER,
    destinationFolder: DESTINATION_FOLDER,
    masterForm: MASTER_FORM,
    nameSeparator: NAME_SEPARATOR,
    formNameSeparator: FORM_NAME_SEPARATOR,
    createResponseSheet: CREATE_RESPONSE_SHEET,
    failIfNamesExist: FAIL_IF_NAMES_EXIST,
    ratingColumns: RATING_COLUMNS,
    roles: ROLES,
    curriculum: CURRICULUM,
  };
  Object.keys(overrides || {}).forEach(k => {
    if (!(k in cfg)) throw new Error('Unknown setting: ' + k);
    cfg[k] = overrides[k];
  });
  return cfg;
}

/**
 * Resolves the folders and the master form, lists the decks, works out every
 * name the run would create, and refuses to continue if those names are
 * already taken. Read-only: it never writes to Drive.
 */
function planKit_(cfg) {
  const customer = String(cfg.customerName || '').trim();
  if (!customer) throw new Error('Set CUSTOMER_NAME at the top of the script.');
  validateCurriculum_(cfg);

  const source = DriveApp.getFolderById(idFrom_(cfg.sourceFolder, 'SOURCE_FOLDER'));
  const dest = DriveApp.getFolderById(idFrom_(cfg.destinationFolder, 'DESTINATION_FOLDER'));
  if (source.getId() === dest.getId()) throw new Error('Source and destination are the same folder.');

  const masterFile = DriveApp.getFileById(idFrom_(cfg.masterForm, 'MASTER_FORM'));
  const masterTitle = FormApp.openById(masterFile.getId()).getTitle();

  const decks = listDecks_(source);
  if (!decks.length) {
    throw new Error('No slide decks found in "' + source.getName() + '". ' +
      'The folder must hold Google Slides or .pptx files directly – subfolders ' +
      'and Drive shortcuts are not followed.');
  }

  const deckNames = decks.map(f => customer + cfg.nameSeparator + f.getName());
  const formTitle = customer + cfg.formNameSeparator + masterTitle;
  const sheetTitle = formTitle + ' (Responses)';

  const planned = deckNames.concat([formTitle], cfg.createResponseSheet ? [sheetTitle] : []);
  const repeated = planned.filter((n, i) => planned.indexOf(n) !== i);
  if (repeated.length) {
    throw new Error('Two decks in "' + source.getName() + '" would get the same name: ' +
      unique_(repeated).join(', ') + '. Rename one of them.');
  }

  let collisions = [];
  if (cfg.failIfNamesExist) {
    const taken = fileNamesIn_(dest);
    collisions = planned.filter(n => taken.indexOf(n) !== -1);
    if (collisions.length) {
      throw new Error('"' + dest.getName() + '" already contains: ' + collisions.join(', ') +
        '. Delete them, or set FAIL_IF_NAMES_EXIST to false to create duplicates.');
    }
  }

  return { source, dest, masterFile, masterTitle, decks, deckNames, formTitle, sheetTitle, collisions };
}

/** Catches the curriculum mistakes that the Forms API reports as unhelpful errors. */
function validateCurriculum_(cfg) {
  if (!Array.isArray(cfg.curriculum) || !cfg.curriculum.length) {
    throw new Error('CURRICULUM is empty.');
  }
  if (!Array.isArray(cfg.ratingColumns) || !cfg.ratingColumns.length) {
    throw new Error('RATING_COLUMNS is empty.');
  }
  if (!Array.isArray(cfg.roles) || !cfg.roles.length) {
    throw new Error('ROLES is empty.');
  }

  const days = [];
  cfg.curriculum.forEach((d, di) => {
    const where = 'CURRICULUM[' + di + ']';
    if (!d || !String(d.day || '').trim()) throw new Error(where + ' has no day name.');
    if (days.indexOf(d.day) !== -1) throw new Error('Two days are both called "' + d.day + '".');
    days.push(d.day);

    if (!Array.isArray(d.modules) || !d.modules.length) {
      throw new Error(where + ' ("' + d.day + '") has no modules.');
    }
    d.modules.forEach((m, mi) => {
      const mWhere = where + '.modules[' + mi + ']';
      if (!m || !String(m.name || '').trim()) throw new Error(mWhere + ' has no module name.');
      if (!Array.isArray(m.topics) || !m.topics.length) {
        throw new Error(mWhere + ' ("' + m.name + '") has no topics. A rating grid needs at least one row.');
      }
      const seen = [];
      m.topics.forEach(t => {
        if (!String(t || '').trim()) throw new Error(mWhere + ' ("' + m.name + '") has an empty topic.');
        if (seen.indexOf(t) !== -1) throw new Error(mWhere + ' ("' + m.name + '") lists "' + t + '" twice.');
        seen.push(t);
      });
    });
  });
}

/**
 * Removes every item from a form.
 *
 * Form items hold the index they had when they were fetched, and deleteItem
 * deletes by that index. Walking forwards therefore deletes the wrong items
 * and then runs off the end of the list, so this walks backwards.
 */
function clearItems_(form) {
  const items = form.getItems();
  for (let i = items.length - 1; i >= 0; i--) form.deleteItem(items[i]);
}

function buildQuestions_(form, cfg) {
  const curriculum = cfg.curriculum;
  const ratingColumns = cfg.ratingColumns;

  form.setProgressBar(true);

  // Page 1 – About You
  form.addSectionHeaderItem()
    .setTitle('About You')
    .setHelpText('General information only – nothing here identifies you.');
  form.addCheckboxItem()
    .setTitle('Which days did you attend?')
    .setChoiceValues(curriculum.map(d => d.day))
    .setRequired(true);
  form.addMultipleChoiceItem()
    .setTitle('Your role')
    .setChoiceValues(cfg.roles)
    .showOtherOption(true);
  form.addMultipleChoiceItem()
    .setTitle('Your experience with Private Cloud Director before this training')
    .setChoiceValues(['None', 'Beginner', 'Intermediate', 'Advanced']);

  // One page per day, one rating grid per module
  curriculum.forEach(d => {
    form.addPageBreakItem()
      .setTitle(d.day)
      .setHelpText('Rate how well each topic was covered. If you did not attend this day, leave this page blank and click Next.');
    d.modules.forEach(m => {
      form.addGridItem()
        .setTitle(m.name)
        .setHelpText('How well was each topic covered?')
        .setRows(m.topics)
        .setColumns(ratingColumns);
    });
    form.addScaleItem()
      .setTitle('Overall, how would you rate ' + d.day + '?')
      .setBounds(1, 5)
      .setLabels('Poor', 'Excellent');
    form.addMultipleChoiceItem()
      .setTitle('How was the pace of this day?')
      .setChoiceValues(['Too slow', 'About right', 'Too fast']);
    form.addParagraphTextItem().setTitle('What was most useful on this day?');
    form.addParagraphTextItem().setTitle('What could be improved for this day?');
  });

  // Trainer & Delivery
  form.addPageBreakItem().setTitle('Trainer & Delivery');
  form.addGridItem()
    .setTitle('Please rate the following')
    .setRows([
      "Trainer's knowledge of PCD",
      'Clarity of explanations',
      'Quality of live demos',
      'Handling of questions',
      'Training materials',
    ])
    .setColumns(ratingColumns)
    .setRequired(true);

  // Overall Feedback
  form.addPageBreakItem().setTitle('Overall Feedback');
  form.addScaleItem()
    .setTitle('Overall, how would you rate the training?')
    .setBounds(1, 5)
    .setLabels('Poor', 'Excellent')
    .setRequired(true);
  form.addScaleItem()
    .setTitle('How confident do you feel operating Private Cloud Director after this training?')
    .setBounds(1, 5)
    .setLabels('Not confident', 'Very confident');
  form.addScaleItem()
    .setTitle('How likely are you to recommend this training to a colleague?')
    .setBounds(0, 10)
    .setLabels('Not at all likely', 'Extremely likely');
  form.addCheckboxItem()
    .setTitle('Which areas would you like covered in more depth?')
    .setChoiceValues(moduleNames_(curriculum))
    .showOtherOption(true);
  form.addParagraphTextItem().setTitle('Any other comments or suggestions?');
}

/** Every module name, in curriculum order, without repeats. */
function moduleNames_(curriculum) {
  const names = [];
  curriculum.forEach(d => d.modules.forEach(m => {
    if (names.indexOf(m.name) === -1) names.push(m.name);
  }));
  return names;
}

/** What previewTrainingKit reports, so the count stays in step with buildQuestions_. */
function countItems_(cfg) {
  let n = 4;                                    // About You header + 3 questions
  cfg.curriculum.forEach(d => { n += 1 + d.modules.length + 4; });  // page break + grids + 4
  n += 2;                                       // Trainer & Delivery page + grid
  n += 5;                                       // Overall page + 3 scales + checkbox
  n += 1;                                       // final comments
  return n;
}

/** Google Slides and PowerPoint files in a folder, sorted by name (Day 1, Day 2, Day 3). */
function listDecks_(folder) {
  const types = [MimeType.GOOGLE_SLIDES, MimeType.MICROSOFT_POWERPOINT];
  const files = [];
  const it = folder.getFiles();
  while (it.hasNext()) {
    const f = it.next();
    if (types.indexOf(f.getMimeType()) !== -1) files.push(f);
  }
  return files.sort((a, b) => a.getName().localeCompare(b.getName(), undefined, { numeric: true }));
}

/** Names of every file sitting directly in a folder. */
function fileNamesIn_(folder) {
  const names = [];
  const it = folder.getFiles();
  while (it.hasNext()) names.push(it.next().getName());
  return names;
}

/**
 * Forms adds its own "Form Responses 1" tab to the new spreadsheet, leaving the
 * empty default sheet behind. Drop it, but only if it is genuinely empty.
 */
function removeEmptyDefaultSheet_(spreadsheetId) {
  const ss = SpreadsheetApp.openById(spreadsheetId);
  const sheets = ss.getSheets();
  if (sheets.length < 2) return;
  sheets.forEach(s => {
    if (ss.getSheets().length > 1 && s.getLastRow() === 0 && s.getLastColumn() === 0) {
      ss.deleteSheet(s);
    }
  });
}

function unique_(values) {
  return values.filter((v, i) => values.indexOf(v) === i);
}

function idFrom_(value, label) {
  const v = String(value || '').trim();
  if (!v || v.indexOf('PASTE_') === 0) throw new Error('Set ' + label + ' at the top of the script.');
  const m = v.match(/[-\w]{25,}/);
  return m ? m[0] : v;
}
