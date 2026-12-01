# PCD Training Kit builder

A standalone [Google Apps Script](https://script.google.com) that assembles the Drive
folder for one customer's **PCD Enablement Program** delivery. One run produces:

1. **A copy of every slide deck** from the template folder, renamed
   `<Customer> – <deck name>`.
2. **A copy of the master feedback form**, titled `<Customer> <master form title>`,
   keeping the master's header image, theme and description, with its questions
   rebuilt from the `CURRICULUM` in the script.
3. **A responses spreadsheet** for that form, linked and sitting in the same folder.

The template decks and the master form are only ever read. Nothing upstream is
renamed, moved or edited.

---

## One-time setup

1. Go to <https://script.google.com> → **New project**.
2. Delete the contents of `Code.gs` and paste in [`Training Kit.js`](Training%20Kit.js).
3. Rename the project to something like *PCD Training Kit builder*.
4. Run **`previewTrainingKit`** once. Google will ask you to authorise the script —
   accept. It needs Drive, Forms and Sheets access, which is listed in
   [`appsscript.json`](appsscript.json).

You only authorise once. After that each delivery is a two-line edit and one run.

> If you prefer to work locally, the repo layout is already
> [clasp](https://github.com/google/clasp)-compatible: `clasp clone <scriptId>`,
> then `clasp push`.

---

## Running it for a customer

1. Create the customer's folder in Drive. **Leave it empty.**
2. Edit the three settings at the top of the script:

   ```js
   const CUSTOMER_NAME      = 'ComputerTalk';
   const SOURCE_FOLDER      = 'https://drive.google.com/drive/folders/...';   // template decks
   const DESTINATION_FOLDER = 'https://drive.google.com/drive/folders/...';   // the customer folder
   ```

   Folder links can be pasted whole — the script pulls the ID out. A bare ID works too.

3. Run **`previewTrainingKit`**. It is read-only: it checks the settings and prints
   exactly what would be created. Nothing is written to Drive.
4. If the preview looks right, run **`createTrainingKit`**.
5. Open **View → Execution log**. It prints the folder link, every deck copied, the
   form's share link, the form's edit link and the responses sheet link.

### Functions you can run

| Function | Writes to Drive? | What it does |
| --- | --- | --- |
| `previewTrainingKit` | No | Validates the settings and logs the plan. Run this first. |
| `createTrainingKit` | Yes | Builds the kit. |
| `dumpMasterForm` | No | Prints every question in the master form, to compare against what the script builds. |

Everything else in the file ends in `_`, which is the Apps Script convention for
"internal"; those are not meant to be run from the editor.

---

## Settings reference

The three at the top change per customer. The rest are set once.

| Setting | Default | Notes |
| --- | --- | --- |
| `CUSTOMER_NAME` | `'ComputerTalk'` | Prefixed to every file name. Trimmed; must not be blank. |
| `SOURCE_FOLDER` | *placeholder* | Folder holding the template decks. |
| `DESTINATION_FOLDER` | *placeholder* | The customer's (empty) folder. |
| `MASTER_FORM` | the shared feedback form | Copied, never edited. |
| `NAME_SEPARATOR` | `' – '` | Between customer and deck name. That is an **en dash**, not a hyphen. |
| `FORM_NAME_SEPARATOR` | `' '` | Between customer and the master form's title, so you get `ComputerTalk PCD Training Feedback` rather than `ComputerTalk – PCD Training Feedback`. Set it to `NAME_SEPARATOR` if you want them to match. |
| `CREATE_RESPONSE_SHEET` | `true` | Set to `false` to skip the spreadsheet. |
| `FAIL_IF_NAMES_EXIST` | `true` | Refuses to run if the destination folder already holds files the run would create, so a re-run cannot quietly double everything. Set to `false` only if you really do want duplicates. |
| `RATING_COLUMNS` | Poor → Excellent | Columns of every rating grid. |
| `ROLES` | 5 roles | Choices for the "Your role" question (plus *Other*). |
| `CURRICULUM` | 3 days | See below. |

---

## Editing the curriculum

`CURRICULUM` is the single source of truth for the form. It is a list of days, each
with a list of modules, each with a list of topics:

```js
{
  day: 'Day 2 – Running Workloads',
  modules: [
    { name: 'Image Library', topics: [
      'Image Library (Glance) overview and architecture',
      'Importing and managing images',
    ]},
  ],
}
```

Changing it changes the form in four places at once:

- the choices on **"Which days did you attend?"** (one per `day`)
- one **page** per day
- one **rating grid** per module, with its `topics` as the rows
- the choices on **"Which areas would you like covered in more depth?"**
  (every module name, de-duplicated, in order)

Rules the script enforces before it touches Drive, because the Forms API reports
these as unhelpful errors deep in the build:

- no two days may share a name (Forms choices must be unique)
- every module needs at least one topic (a grid cannot have zero rows)
- no topic may be blank or repeated within its module

Recap and Q&A slots are deliberately left out — there is nothing useful to rate.

---

## Shape of the generated form

| Page | Contents |
| --- | --- |
| About You | Days attended (**required**), role (+ *Other*), prior PCD experience |
| One per day | A rating grid per module, an overall 1–5 for the day, a pace question, and two free-text boxes. All optional, so an attendee who missed a day can click straight through. |
| Trainer & Delivery | One **required** grid: knowledge, clarity, demos, handling of questions, materials |
| Overall Feedback | Overall 1–5 (**required**), confidence 1–5, recommendation 0–10, areas to go deeper, free-text comments |

A progress bar is switched on.

---

## Troubleshooting

| Message | Cause |
| --- | --- |
| `Set SOURCE_FOLDER at the top of the script.` | A `PASTE_…` placeholder is still there, or the setting is blank. |
| `No slide decks found in "…"` | The folder has no Google Slides or `.pptx` files **directly** inside it. Subfolders are not searched and Drive shortcuts are not followed — put real files in the folder. |
| `"…" already contains: …` | The kit is already there. Empty the folder, or set `FAIL_IF_NAMES_EXIST` to `false`. |
| `Source and destination are the same folder.` | Both links point at the same place. |
| `Two decks in "…" would get the same name` | Two templates share a file name. Rename one. |
| `CURRICULUM[1].modules[0] ("…") has no topics.` | A module was left with an empty `topics` list. |
| `No folder with the id …` / `Not found` | Wrong link, or the folder is not shared with the account running the script. |
| `Exceeded maximum execution time` | Apps Script stops at 6 minutes. Big decks copy slowly; copy the largest by hand and move it into the folder, or split the run. |

### Known limits

- Only files sitting **directly** in the source folder are copied; subfolders and
  shortcuts are skipped.
- If `createTrainingKit` fails partway (a Drive hiccup, the 6-minute limit), the
  files it already copied stay behind. Everything that can be checked up front is
  checked up front, but a mid-run failure still needs the folder emptied before
  you retry.

---

## Tests

The script runs inside Google's servers against live Drive data, which is a poor
place to find out something is wrong. The suite instead runs it on Node against an
in-memory stand-in for `DriveApp`, `FormApp`, `SpreadsheetApp` and `Logger`, so the
whole build can be exercised in milliseconds with no Google account and nothing
written to anyone's Drive.

```bash
npm test          # 33 tests
npm run test:watch
npm run lint      # syntax check only
```

No dependencies — it uses the Node built-in test runner. Node 18 or newer.

| File | Role |
| --- | --- |
| [`test/mock-apps-script.js`](test/mock-apps-script.js) | The fake Google services. |
| [`test/harness.js`](test/harness.js) | Loads `Training Kit.js` into a sandbox and builds a realistic Drive fixture. |
| [`test/training-kit.test.js`](test/training-kit.test.js) | The tests. |

The mock is deliberately **strict wherever the real API is strict** — notably, form
items remember the index they had when they were fetched, and `deleteItem` deletes
by that index. That is what makes the "no master question survives into the copy"
test meaningful rather than decorative; see [`REVIEW.md`](REVIEW.md).

### Adding a test

```js
test('what you expect to be true', () => {
  const k = fixture();                       // Drive with template decks + master form
  k.call('createTrainingKit', k.settings);   // run it
  const form = k.inspect.formIn(k.destId);   // inspect the result
  assert.equal(form.items.length, 37);
});
```

`fixture()` takes `{ deckNames, settings }` if you need a different starting point,
and `k.call('createTrainingKit', {...k.settings, customerName: 'Acme'})` overrides
any setting without editing the script. `failure(fn)` returns the message from a
call that is expected to throw.
# SA-PCD-Training
