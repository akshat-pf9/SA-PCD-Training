'use strict';

const { test } = require('node:test');
const assert = require('node:assert/strict');

const { load, fixture, failure, MimeType } = require('./harness');

// ===================== Settings and validation =====================

test('refuses to run while the folder links are still placeholders', () => {
  const k = fixture();
  const msg = failure(() => k.call('createTrainingKit',
    Object.assign({}, k.settings, { sourceFolder: 'PASTE_TEMPLATE_DECKS_FOLDER_LINK_HERE' })));
  assert.match(msg, /Set SOURCE_FOLDER/);
});

test('refuses to run without a customer name', () => {
  const k = fixture();
  const msg = failure(() => k.call('createTrainingKit',
    Object.assign({}, k.settings, { customerName: '   ' })));
  assert.match(msg, /Set CUSTOMER_NAME/);
});

test('refuses to copy a folder into itself', () => {
  const k = fixture();
  const msg = failure(() => k.call('createTrainingKit',
    Object.assign({}, k.settings, { destinationFolder: k.settings.sourceFolder })));
  assert.match(msg, /same folder/);
});

test('a mistyped setting name is reported rather than silently ignored', () => {
  const k = fixture();
  const msg = failure(() => k.call('createTrainingKit',
    Object.assign({}, k.settings, { customer_name: 'Acme' })));
  assert.match(msg, /Unknown setting: customer_name/);
});

test('a module with no topics is caught before the Forms API sees it', () => {
  const k = fixture();
  const msg = failure(() => k.call('createTrainingKit', Object.assign({}, k.settings, {
    curriculum: [{ day: 'Day 1', modules: [{ name: 'Empty module', topics: [] }] }],
  })));
  assert.match(msg, /"Empty module".*no topics/);
});

test('a topic listed twice in one module is reported with its location', () => {
  const k = fixture();
  const msg = failure(() => k.call('createTrainingKit', Object.assign({}, k.settings, {
    curriculum: [{ day: 'Day 1', modules: [{ name: 'Networking', topics: ['OVN', 'OVN'] }] }],
  })));
  assert.match(msg, /CURRICULUM\[0\]\.modules\[0\] \("Networking"\) lists "OVN" twice/);
});

test('two days with the same name are rejected (Forms needs unique choices)', () => {
  const k = fixture();
  const msg = failure(() => k.call('createTrainingKit', Object.assign({}, k.settings, {
    curriculum: [
      { day: 'Day 1', modules: [{ name: 'A', topics: ['x'] }] },
      { day: 'Day 1', modules: [{ name: 'B', topics: ['y'] }] },
    ],
  })));
  assert.match(msg, /Two days are both called "Day 1"/);
});

test('an empty curriculum is rejected', () => {
  const k = fixture();
  assert.match(
    failure(() => k.call('createTrainingKit', Object.assign({}, k.settings, { curriculum: [] }))),
    /CURRICULUM is empty/);
});

test('the curriculum shipped in the script passes its own validation', () => {
  const k = load();
  const cfg = k.call('settings_', {});
  assert.doesNotThrow(() => k.call('validateCurriculum_', cfg));
  assert.equal(cfg.curriculum.length, 3);
});

// ===================== Link parsing =====================

test('idFrom_ accepts full URLs and bare ids', () => {
  const k = load();
  const id = '1epEoa0-vmNXUYxt4ZGHCmiysfKW5tLS5nKj_JPXwXVQ';
  const cases = [
    `https://docs.google.com/forms/d/${id}/edit`,
    `https://drive.google.com/drive/folders/${id}?usp=sharing`,
    `https://docs.google.com/spreadsheets/d/${id}/edit#gid=0`,
    `  ${id}  `,
  ];
  cases.forEach(v => assert.equal(k.call('idFrom_', v, 'TEST'), id, `failed for ${v}`));
});

// ===================== Which files count as decks =====================

test('only Slides and PowerPoint files are copied, in numeric day order', () => {
  const k = fixture();
  k.call('createTrainingKit', k.settings);

  const copied = k.inspect.namesIn(k.destId).filter(n => n.includes('–') && !n.includes('Feedback'));
  assert.deepEqual(copied, [
    'ComputerTalk – Day 1 – Foundations',
    'ComputerTalk – Day 2 – Running Workloads',
    'ComputerTalk – Day 10 – Appendix',
  ]);
});

test('an empty template folder gives an error that explains what is missing', () => {
  const k = fixture();
  const emptyId = k.inspect.addFolder('Nothing here');
  const msg = failure(() => k.call('createTrainingKit',
    Object.assign({}, k.settings, { sourceFolder: emptyId })));
  assert.match(msg, /No slide decks found in "Nothing here"/);
  assert.match(msg, /shortcuts are not followed/);
});

test('two template decks with the same name are reported instead of silently colliding', () => {
  const k = fixture({ deckNames: ['Day 1', 'Day 1'] });
  const msg = failure(() => k.call('createTrainingKit', k.settings));
  assert.match(msg, /would get the same name: ComputerTalk – Day 1/);
});

// ===================== The read-only entry points =====================

test('previewTrainingKit writes nothing to Drive', () => {
  const k = fixture();
  const before = k.inspect.snapshot();
  const plan = k.call('previewTrainingKit', k.settings);
  assert.equal(k.inspect.snapshot(), before, 'preview must not change Drive');

  assert.deepEqual(plan.deckNames, [
    'ComputerTalk – Day 1 – Foundations',
    'ComputerTalk – Day 2 – Running Workloads',
    'ComputerTalk – Day 10 – Appendix',
  ]);
  assert.equal(plan.formTitle, 'ComputerTalk PCD Training Feedback');
  assert.equal(plan.sheetTitle, 'ComputerTalk PCD Training Feedback (Responses)');
  assert.ok(k.inspect.log.some(l => l.startsWith('PREVIEW ONLY')));
});

test('dumpMasterForm lists the master questions and writes nothing', () => {
  const k = fixture();
  const before = k.inspect.snapshot();
  const lines = k.call('dumpMasterForm', k.settings);
  assert.equal(k.inspect.snapshot(), before, 'dump must not change Drive');
  assert.equal(lines[0], 'Title: PCD Training Feedback');
  assert.equal(lines.length, 6);                               // title + 5 items
  assert.match(lines[2], /Old master question 1 \| a \/ b/);
});

test('the preview item count matches what the build actually creates', () => {
  const k = fixture();
  const cfg = k.call('settings_', k.settings);
  const predicted = k.call('countItems_', cfg);
  k.call('createTrainingKit', k.settings);
  assert.equal(k.inspect.formIn(k.destId).items.length, predicted);
});

// ===================== Nothing upstream is modified =====================

test('the template folder is left exactly as it was', () => {
  const k = fixture();
  const before = k.inspect.namesIn(k.sourceId).sort();
  k.call('createTrainingKit', k.settings);
  assert.deepEqual(k.inspect.namesIn(k.sourceId).sort(), before);
});

test('the master form keeps its title and its own questions', () => {
  const k = fixture();
  k.call('createTrainingKit', k.settings);
  const master = k.inspect.formModel(k.masterId);
  assert.equal(master.title, 'PCD Training Feedback');
  assert.equal(master.items.length, 5);
  assert.equal(master.destinationId, null);
  assert.equal(k.inspect.node(k.masterId).parent, k.inspect.ROOT, 'master must not be moved');
});

// ===================== The generated form =====================

test('no question from the master form survives into the copy', () => {
  const k = fixture();
  k.call('createTrainingKit', k.settings);
  const leftovers = k.inspect.formIn(k.destId).items.filter(i => /^Old master/.test(i.title));
  assert.deepEqual(leftovers, [], 'the copied form still holds the master questions');
});

test('deleting form items forwards really does break, so the test above has teeth', () => {
  // Guards the fix in clearItems_: this is the naive version of that loop.
  const k = fixture();
  const form = k.globals.FormApp.openById(k.masterId);
  assert.throws(
    () => form.getItems().forEach(item => form.deleteItem(item)),
    /no longer exists/);
});

test('the form is titled and named after the customer', () => {
  const k = fixture();
  k.call('createTrainingKit', k.settings);
  const form = k.inspect.formIn(k.destId);
  assert.equal(form.title, 'ComputerTalk PCD Training Feedback');
  assert.equal(k.inspect.node(form.id).name, 'ComputerTalk PCD Training Feedback');
  assert.equal(form.progressBar, true);
});

test('there is one page per day plus About You, Trainer and Overall', () => {
  const k = fixture();
  k.call('createTrainingKit', k.settings);
  const items = k.inspect.formIn(k.destId).items;
  const pages = items.filter(i => i.type === 'PAGE_BREAK').map(i => i.title);
  assert.deepEqual(pages, [
    'Day 1 – Foundations and Platform Setup',
    'Day 2 – Running Workloads',
    'Day 3 – Networking, Resilience and Automation',
    'Trainer & Delivery',
    'Overall Feedback',
  ]);
  assert.equal(items[0].title, 'About You');
});

test('every module becomes a rating grid with its topics as rows', () => {
  const k = fixture();
  const cfg = k.call('settings_', k.settings);
  k.call('createTrainingKit', k.settings);

  const grids = k.inspect.formIn(k.destId).items.filter(i => i.type === 'GRID');
  const modules = [];
  cfg.curriculum.forEach(d => d.modules.forEach(m => modules.push(m)));

  assert.equal(grids.length, modules.length + 1, 'one grid per module, plus Trainer & Delivery');
  modules.forEach((m, i) => {
    assert.equal(grids[i].title, m.name);
    assert.deepEqual(grids[i].rows, m.topics);
    assert.deepEqual(grids[i].columns, cfg.ratingColumns);
    assert.equal(grids[i].required, false, 'day grids stay optional so a page can be skipped');
  });

  const trainer = grids[grids.length - 1];
  assert.equal(trainer.title, 'Please rate the following');
  assert.equal(trainer.required, true);
  assert.equal(trainer.rows.length, 5);
});

test('the attendance question is required and lists every day', () => {
  const k = fixture();
  const cfg = k.call('settings_', k.settings);
  k.call('createTrainingKit', k.settings);
  const q = k.inspect.formIn(k.destId).items.find(i => i.title === 'Which days did you attend?');
  assert.ok(q, 'attendance question missing');
  assert.equal(q.required, true);
  assert.deepEqual(q.choices, cfg.curriculum.map(d => d.day));
});

test('the role question offers the configured roles plus Other', () => {
  const k = fixture();
  const cfg = k.call('settings_', k.settings);
  k.call('createTrainingKit', k.settings);
  const q = k.inspect.formIn(k.destId).items.find(i => i.title === 'Your role');
  assert.deepEqual(q.choices, cfg.roles);
  assert.equal(q.hasOther, true);
});

test('the deep-dive question lists each module once, in curriculum order', () => {
  const k = fixture();
  k.call('createTrainingKit', Object.assign({}, k.settings, {
    curriculum: [
      { day: 'Day 1', modules: [{ name: 'Networking', topics: ['a'] }, { name: 'Storage', topics: ['b'] }] },
      { day: 'Day 2', modules: [{ name: 'Networking', topics: ['c'] }, { name: 'Compute', topics: ['d'] }] },
    ],
  }));
  const q = k.inspect.formIn(k.destId).items
    .find(i => i.title === 'Which areas would you like covered in more depth?');
  assert.deepEqual(q.choices, ['Networking', 'Storage', 'Compute']);
});

test('the recommendation question is a 0-10 scale and the overall rating is required', () => {
  const k = fixture();
  k.call('createTrainingKit', k.settings);
  const items = k.inspect.formIn(k.destId).items;

  const nps = items.find(i => /recommend this training/.test(i.title));
  assert.equal(nps.lower, 0);
  assert.equal(nps.upper, 10);

  const overall = items.find(i => i.title === 'Overall, how would you rate the training?');
  assert.equal(overall.required, true);
  assert.deepEqual([overall.lower, overall.upper], [1, 5]);
});

// ===================== The responses sheet =====================

test('the responses sheet is linked, moved into the folder and tidied up', () => {
  const k = fixture();
  k.call('createTrainingKit', k.settings);

  const sheet = k.inspect.sheetIn(k.destId);
  assert.ok(sheet, 'no responses sheet in the destination folder');
  assert.equal(k.inspect.node(sheet.id).name, 'ComputerTalk PCD Training Feedback (Responses)');
  assert.equal(k.inspect.formIn(k.destId).destinationId, sheet.id);
  assert.deepEqual(sheet.sheets.map(s => s.name), ['Form Responses 1'],
    'the empty default Sheet1 should be gone');
});

test('no sheet is created when createResponseSheet is off', () => {
  const k = fixture();
  const out = k.call('createTrainingKit', Object.assign({}, k.settings, { createResponseSheet: false }));
  assert.equal(k.inspect.sheetIn(k.destId), null);
  assert.equal(k.inspect.formIn(k.destId).destinationId, null);
  assert.equal(out.responsesUrl, '');
});

// ===================== Running it twice =====================

test('a second run on the same folder stops instead of duplicating the kit', () => {
  const k = fixture();
  k.call('createTrainingKit', k.settings);
  const after = k.inspect.namesIn(k.destId).sort();

  const msg = failure(() => k.call('createTrainingKit', k.settings));
  assert.match(msg, /already contains/);
  assert.match(msg, /ComputerTalk – Day 1 – Foundations/);
  assert.deepEqual(k.inspect.namesIn(k.destId).sort(), after, 'the failed run must change nothing');
});

test('duplicates are allowed once failIfNamesExist is turned off', () => {
  const k = fixture();
  k.call('createTrainingKit', k.settings);
  const settings = Object.assign({}, k.settings, { failIfNamesExist: false });
  assert.doesNotThrow(() => k.call('createTrainingKit', settings));
  assert.equal(k.inspect.namesIn(k.destId).filter(n => n === 'ComputerTalk – Day 1 – Foundations').length, 2);
});

// ===================== What the run hands back =====================

test('createTrainingKit returns the copies it made and logs the links', () => {
  const k = fixture();
  const out = k.call('createTrainingKit', k.settings);

  assert.equal(out.decks.length, 3);
  assert.equal(out.decks[0].getName(), 'ComputerTalk – Day 1 – Foundations');
  assert.match(out.form.getPublishedUrl(), /viewform$/);
  assert.match(out.responsesUrl, /spreadsheets/);
  assert.equal(out.folder.getId(), k.destId);

  assert.ok(k.inspect.log.some(l => l === 'Kit created for ComputerTalk'));
  assert.ok(k.inspect.log.some(l => l.startsWith('Feedback form (share with attendees):')));
});

test('a .pptx template is copied as a deck, keeping its file type', () => {
  const k = fixture();
  const out = k.call('createTrainingKit', k.settings);
  const pptx = out.decks.find(d => d.getName().includes('Day 10'));
  assert.equal(pptx.getName(), 'ComputerTalk \u2013 Day 10 \u2013 Appendix');
  assert.equal(pptx.getMimeType(), MimeType.MICROSOFT_POWERPOINT);
});
