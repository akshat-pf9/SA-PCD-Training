'use strict';

/**
 * A small in-memory stand-in for the Google Apps Script services the kit
 * script uses: DriveApp, FormApp, SpreadsheetApp, MimeType and Logger.
 *
 * It is deliberately strict where the real API is strict, because that is the
 * whole point of the exercise:
 *
 *   - Form items remember the index they had when they were fetched, and
 *     deleteItem deletes by that index. Deleting forwards therefore corrupts
 *     the list and then throws, exactly as it does in Apps Script. This is
 *     what makes the "no master questions left over" test meaningful.
 *   - setChoiceValues / setRows / setColumns reject empty lists.
 *   - getFolderById / getFileById throw on an unknown id.
 *   - A new spreadsheet is created in My Drive and has to be moved.
 *   - setDestination adds a "Form Responses 1" sheet to the target.
 */

const MimeType = {
  GOOGLE_SLIDES: 'application/vnd.google-apps.presentation',
  MICROSOFT_POWERPOINT: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  GOOGLE_FORMS: 'application/vnd.google-apps.form',
  GOOGLE_SHEETS: 'application/vnd.google-apps.spreadsheet',
  GOOGLE_DOCS: 'application/vnd.google-apps.document',
  PDF: 'application/pdf',
};

const ItemType = {
  SECTION_HEADER: 'SECTION_HEADER',
  CHECKBOX: 'CHECKBOX',
  MULTIPLE_CHOICE: 'MULTIPLE_CHOICE',
  GRID: 'GRID',
  SCALE: 'SCALE',
  PARAGRAPH_TEXT: 'PARAGRAPH_TEXT',
  PAGE_BREAK: 'PAGE_BREAK',
  TEXT: 'TEXT',
};

function createEnvironment() {
  let nextId = 0;
  const newId = (prefix) => `${prefix}_${String(++nextId).padStart(3, '0')}_aaaaaaaaaaaaaaaaaaaaaaaa`;

  /** Every Drive object lives here. */
  const drive = new Map();      // id -> node
  const forms = new Map();      // id -> FormModel
  const sheetsById = new Map(); // id -> SpreadsheetModel
  const log = [];
  const ROOT = 'root_folder_aaaaaaaaaaaaaaaaaaaaaaaa';

  drive.set(ROOT, { id: ROOT, name: 'My Drive', mimeType: 'application/vnd.google-apps.folder', parent: null });

  // ---------- model helpers ----------

  function addFolder(name, parent = ROOT) {
    const id = newId('folder');
    drive.set(id, { id, name, mimeType: 'application/vnd.google-apps.folder', parent });
    return id;
  }

  function addFile(name, mimeType, parent) {
    const id = newId('file');
    drive.set(id, { id, name, mimeType, parent });
    return id;
  }

  function addForm(name, items = [], parent = ROOT) {
    const id = addFile(name, MimeType.GOOGLE_FORMS, parent);
    forms.set(id, {
      id,
      title: name,
      items: items.map(cloneItemSpec),
      progressBar: false,
      destinationId: null,
      destinationType: null,
    });
    return id;
  }

  function cloneItemSpec(spec) {
    return Object.assign({ title: '', helpText: '', required: false, choices: [], rows: [], columns: [] }, spec);
  }

  // ---------- Form items ----------

  /**
   * A handle onto one item of a form. It captures its index at creation /
   * fetch time, like the real Item object does.
   */
  class Item {
    constructor(form, data, index) {
      this._form = form;
      this._data = data;
      this._index = index;
    }
    getIndex() { return this._index; }
    getType() { return this._data.type; }
    getTitle() { return this._data.title; }
    getHelpText() { return this._data.helpText; }
    setTitle(t) { this._data.title = t; return this; }
    setHelpText(t) { this._data.helpText = t; return this; }
    setRequired(b) { this._data.required = !!b; return this; }
    isRequired() { return this._data.required; }

    setChoiceValues(values) {
      assertNonEmptyList(values, 'setChoiceValues');
      this._data.choices = values.slice();
      return this;
    }
    getChoices() { return this._data.choices.map(v => ({ getValue: () => v })); }
    showOtherOption(b) { this._data.hasOther = !!b; return this; }
    hasOtherOption() { return !!this._data.hasOther; }

    setRows(rows) {
      assertNonEmptyList(rows, 'setRows');
      this._data.rows = rows.slice();
      return this;
    }
    setColumns(cols) {
      assertNonEmptyList(cols, 'setColumns');
      this._data.columns = cols.slice();
      return this;
    }
    getRows() { return this._data.rows.slice(); }
    getColumns() { return this._data.columns.slice(); }

    setBounds(lo, hi) {
      if (!(lo === 0 || lo === 1)) throw new Error('Scale lower bound must be 0 or 1.');
      if (hi <= lo || hi > 10) throw new Error('Scale upper bound must be between lower+1 and 10.');
      this._data.lower = lo;
      this._data.upper = hi;
      return this;
    }
    setLabels(lo, hi) { this._data.lowerLabel = lo; this._data.upperLabel = hi; return this; }
    getLowerBound() { return this._data.lower; }
    getUpperBound() { return this._data.upper; }
    getLeftLabel() { return this._data.lowerLabel; }
    getRightLabel() { return this._data.upperLabel; }

    asMultipleChoiceItem() { return this.expect(ItemType.MULTIPLE_CHOICE); }
    asCheckboxItem() { return this.expect(ItemType.CHECKBOX); }
    asGridItem() { return this.expect(ItemType.GRID); }
    asScaleItem() { return this.expect(ItemType.SCALE); }
    asParagraphTextItem() { return this.expect(ItemType.PARAGRAPH_TEXT); }
    asPageBreakItem() { return this.expect(ItemType.PAGE_BREAK); }
    asSectionHeaderItem() { return this.expect(ItemType.SECTION_HEADER); }
    expect(type) {
      if (this._data.type !== type) {
        throw new Error(`Cannot convert an item of type ${this._data.type} to ${type}.`);
      }
      return this;
    }
  }

  function assertNonEmptyList(values, where) {
    if (!Array.isArray(values) || values.length === 0) {
      throw new Error(`${where} needs at least one value.`);
    }
    values.forEach(v => {
      if (typeof v !== 'string' || v.trim() === '') {
        throw new Error(`${where} does not accept empty values.`);
      }
    });
  }

  class Form {
    constructor(model) { this._m = model; }

    getId() { return this._m.id; }
    getTitle() { return this._m.title; }
    setTitle(t) {
      this._m.title = t;
      drive.get(this._m.id).name = t;   // renaming a form renames the Drive file
      return this;
    }
    setProgressBar(b) { this._m.progressBar = !!b; return this; }
    hasProgressBar() { return this._m.progressBar; }
    getPublishedUrl() { return `https://docs.google.com/forms/d/e/${this._m.id}/viewform`; }
    getEditUrl() { return `https://docs.google.com/forms/d/${this._m.id}/edit`; }

    getItems() { return this._m.items.map((d, i) => new Item(this, d, i)); }

    /** Deletes by the index the handle was given — the real API's behaviour. */
    deleteItem(item) {
      const index = typeof item === 'number' ? item : item.getIndex();
      if (index < 0 || index >= this._m.items.length) {
        throw new Error(`The item at index ${index} no longer exists (the form has ${this._m.items.length} items).`);
      }
      this._m.items.splice(index, 1);
      return this;
    }

    _add(type) {
      const data = cloneItemSpec({ type });
      this._m.items.push(data);
      return new Item(this, data, this._m.items.length - 1);
    }
    addSectionHeaderItem() { return this._add(ItemType.SECTION_HEADER); }
    addCheckboxItem() { return this._add(ItemType.CHECKBOX); }
    addMultipleChoiceItem() { return this._add(ItemType.MULTIPLE_CHOICE); }
    addGridItem() { return this._add(ItemType.GRID); }
    addScaleItem() { return this._add(ItemType.SCALE); }
    addParagraphTextItem() { return this._add(ItemType.PARAGRAPH_TEXT); }
    addPageBreakItem() { return this._add(ItemType.PAGE_BREAK); }

    setDestination(type, id) {
      if (type !== DestinationType.SPREADSHEET) throw new Error('Unsupported destination type.');
      const ss = sheetsById.get(id);
      if (!ss) throw new Error(`No spreadsheet with id ${id}.`);
      this._m.destinationType = type;
      this._m.destinationId = id;
      ss.sheets.push({ name: 'Form Responses 1', rows: 1 });  // header row
      return this;
    }
    getDestinationId() { return this._m.destinationId; }
  }

  const DestinationType = { SPREADSHEET: 'SPREADSHEET' };

  // ---------- Drive ----------

  class DriveFile {
    constructor(node) { this._n = node; }
    getId() { return this._n.id; }
    getName() { return this._n.name; }
    getMimeType() { return this._n.mimeType; }
    getUrl() { return `https://drive.google.com/file/d/${this._n.id}/view`; }
    setName(n) { this._n.name = n; return this; }
    moveTo(folder) { this._n.parent = folder.getId(); return this; }

    makeCopy(name, folder) {
      const parent = folder ? folder.getId() : this._n.parent;
      const copyId = addFile(name, this._n.mimeType, parent);
      if (forms.has(this._n.id)) {
        const src = forms.get(this._n.id);
        forms.set(copyId, {
          id: copyId,
          title: name,
          // A copy carries the master's questions across, and no destination.
          items: src.items.map(d => Object.assign({}, d, {
            choices: d.choices.slice(), rows: d.rows.slice(), columns: d.columns.slice(),
          })),
          progressBar: src.progressBar,
          destinationId: null,
          destinationType: null,
        });
      }
      return new DriveFile(drive.get(copyId));
    }
  }

  class DriveFolder {
    constructor(node) { this._n = node; }
    getId() { return this._n.id; }
    getName() { return this._n.name; }
    getUrl() { return `https://drive.google.com/drive/folders/${this._n.id}`; }
    getFiles() {
      const kids = [...drive.values()]
        .filter(n => n.parent === this._n.id && n.mimeType !== 'application/vnd.google-apps.folder')
        .map(n => new DriveFile(n));
      let i = 0;
      return { hasNext: () => i < kids.length, next: () => kids[i++] };
    }
  }

  const DriveApp = {
    getFolderById(id) {
      const n = drive.get(id);
      if (!n || n.mimeType !== 'application/vnd.google-apps.folder') {
        throw new Error(`No folder with the id ${id}. (Not found)`);
      }
      return new DriveFolder(n);
    },
    getFileById(id) {
      const n = drive.get(id);
      if (!n || n.mimeType === 'application/vnd.google-apps.folder') {
        throw new Error(`No file with the id ${id}. (Not found)`);
      }
      return new DriveFile(n);
    },
  };

  const FormApp = {
    ItemType,
    DestinationType,
    openById(id) {
      const m = forms.get(id);
      if (!m) throw new Error(`No form with the id ${id}.`);
      return new Form(m);
    },
  };

  // ---------- Spreadsheets ----------

  class Sheet {
    constructor(model) { this._s = model; }
    getName() { return this._s.name; }
    getLastRow() { return this._s.rows || 0; }
    getLastColumn() { return this._s.rows ? 1 : 0; }
  }

  class Spreadsheet {
    constructor(model) { this._m = model; }
    getId() { return this._m.id; }
    getName() { return drive.get(this._m.id).name; }
    getUrl() { return `https://docs.google.com/spreadsheets/d/${this._m.id}/edit`; }
    getSheets() { return this._m.sheets.map(s => new Sheet(s)); }
    deleteSheet(sheet) {
      if (this._m.sheets.length < 2) throw new Error('Cannot remove the last sheet.');
      const i = this._m.sheets.findIndex(s => s.name === sheet.getName());
      if (i === -1) throw new Error('That sheet is not part of this spreadsheet.');
      this._m.sheets.splice(i, 1);
      return this;
    }
  }

  const SpreadsheetApp = {
    create(name) {
      const id = addFile(name, MimeType.GOOGLE_SHEETS, ROOT);   // lands in My Drive
      sheetsById.set(id, { id, sheets: [{ name: 'Sheet1', rows: 0 }] });
      return new Spreadsheet(sheetsById.get(id));
    },
    openById(id) {
      const m = sheetsById.get(id);
      if (!m) throw new Error(`No spreadsheet with the id ${id}.`);
      return new Spreadsheet(m);
    },
    flush() { /* no-op */ },
  };

  const Logger = { log: (msg) => { log.push(String(msg)); } };

  // ---------- inspection helpers for the tests ----------

  const inspect = {
    ROOT,
    log,
    addFolder,
    addFile,
    addForm,
    node: (id) => drive.get(id),
    formModel: (id) => forms.get(id),
    sheetModel: (id) => sheetsById.get(id),
    /** Names of the files sitting directly in a folder. */
    namesIn(folderId) {
      return [...drive.values()]
        .filter(n => n.parent === folderId && n.mimeType !== 'application/vnd.google-apps.folder')
        .map(n => n.name);
    },
    /** The one form whose Drive parent is this folder. */
    formIn(folderId) {
      const n = [...drive.values()].find(x => x.parent === folderId && x.mimeType === MimeType.GOOGLE_FORMS);
      return n ? forms.get(n.id) : null;
    },
    sheetIn(folderId) {
      const n = [...drive.values()].find(x => x.parent === folderId && x.mimeType === MimeType.GOOGLE_SHEETS);
      return n ? sheetsById.get(n.id) : null;
    },
    /** A snapshot of the whole of Drive, to prove read-only paths changed nothing. */
    snapshot() {
      return JSON.stringify({
        drive: [...drive.values()].map(n => [n.id, n.name, n.mimeType, n.parent]).sort(),
        forms: [...forms.values()].map(f => [f.id, f.title, JSON.stringify(f.items), f.destinationId]).sort(),
        sheets: [...sheetsById.values()].map(s => [s.id, JSON.stringify(s.sheets)]).sort(),
      });
    },
  };

  return { globals: { DriveApp, FormApp, SpreadsheetApp, MimeType, Logger }, inspect };
}

module.exports = { createEnvironment, MimeType, ItemType };
