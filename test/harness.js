'use strict';

const fs = require('node:fs');
const path = require('node:path');

const { createEnvironment, MimeType } = require('./mock-apps-script');

const SCRIPT_PATH = path.join(__dirname, '..', 'Training Kit.js');
const SOURCE = fs.readFileSync(SCRIPT_PATH, 'utf8');

/**
 * Runs "Training Kit.js" in a fresh sandbox wired to a fresh mock Drive.
 *
 * Apps Script has no modules: the file is a flat list of top-level consts and
 * functions, and the Google services are ambient globals. Wrapping the source
 * in a function and passing the mocks in as parameters reproduces that shape
 * exactly, and - unlike a vm context - leaves the script using this realm's
 * Array and Object, so assert.deepStrictEqual works on what it returns.
 *
 * The trailing accessor is a direct eval, so read() can reach the top-level
 * `const` settings and CURRICULUM as well as the functions.
 */
function load() {
  const { globals, inspect } = createEnvironment();
  const names = Object.keys(globals);
  const factory = new Function(...names, `${SOURCE}\n;return function (expr) { return eval(expr); };`);

  const read = factory(...names.map(n => globals[n]));
  const call = (name, ...args) => read(name)(...args);
  return { inspect, read, call, globals };
}

/**
 * A realistic starting point: a template folder with three decks plus some
 * files that are not decks, an empty customer folder, and a master form that
 * already holds a few questions (so we can prove they are cleared out).
 */
function fixture(options = {}) {
  const kit = load();
  const { inspect } = kit;

  const sourceId = inspect.addFolder('PCD Training – Template Decks');
  const destId = inspect.addFolder('ComputerTalk – PCD Training');

  const deckNames = options.deckNames || [
    'Day 2 – Running Workloads',
    'Day 10 – Appendix',
    'Day 1 – Foundations',
  ];
  deckNames.forEach((n, i) => {
    const mime = i === 1 ? MimeType.MICROSOFT_POWERPOINT : MimeType.GOOGLE_SLIDES;
    inspect.addFile(n, mime, sourceId);
  });

  // Things in the template folder that must be left alone.
  inspect.addFile('Trainer notes', MimeType.GOOGLE_DOCS, sourceId);
  inspect.addFile('Attendance', MimeType.GOOGLE_SHEETS, sourceId);
  inspect.addFile('Legacy handout.pdf', MimeType.PDF, sourceId);

  const masterId = inspect.addForm('PCD Training Feedback', [
    { type: 'SECTION_HEADER', title: 'Old master section' },
    { type: 'MULTIPLE_CHOICE', title: 'Old master question 1', choices: ['a', 'b'] },
    { type: 'PAGE_BREAK', title: 'Old master page' },
    { type: 'GRID', title: 'Old master grid', rows: ['r1'], columns: ['c1'] },
    { type: 'PARAGRAPH_TEXT', title: 'Old master comments' },
  ]);

  const settings = Object.assign({
    customerName: 'ComputerTalk',
    sourceFolder: `https://drive.google.com/drive/folders/${sourceId}`,
    destinationFolder: `https://drive.google.com/drive/folders/${destId}`,
    masterForm: `https://docs.google.com/forms/d/${masterId}/edit`,
  }, options.settings || {});

  return Object.assign(kit, { sourceId, destId, masterId, settings });
}

/** The error message from a call that is expected to throw. */
function failure(fn) {
  try {
    fn();
  } catch (e) {
    return e.message;
  }
  throw new Error('Expected this to throw, but it returned normally.');
}

module.exports = { load, fixture, failure, MimeType, SCRIPT_PATH };
