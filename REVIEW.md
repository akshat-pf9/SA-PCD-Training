# Review of the original script

What the review found, what changed, and what was deliberately left alone.

This folder is not a git repo, so there is no copy of the original file — every
behavioural difference is listed below.

---

## 1. Blocking bug: the copied form was never cleared

```js
form.getItems().forEach(item => form.deleteItem(item));   // original
```

An Apps Script `Item` is a handle that remembers the index it had when
`getItems()` returned it, and `deleteItem` deletes **by that index**. Walking
forwards therefore shifts every later item out from under its own handle:

| Step | Form before | Handle says | Actually deleted | Form after |
| --- | --- | --- | --- | --- |
| 1 | A B C D | index 0 | A | B C D |
| 2 | B C D | index 1 | **C** | B D |
| 3 | B D | index 2 | — out of range → **throws** | B D |

So the run either leaves the master's questions interleaved with the new ones,
or dies partway with a half-built form and the decks already copied.

**Fixed** by walking backwards, in a named `clearItems_` with the reason written
down next to it:

```js
const items = form.getItems();
for (let i = items.length - 1; i >= 0; i--) form.deleteItem(items[i]);
```

The mock reproduces the index behaviour exactly, so this is covered by a real
test rather than an assertion that would pass either way. Putting the old loop
back fails 18 of the 33 tests.

## 2. Re-running the script silently doubled the kit

Nothing checked the destination folder, so a second run — after a typo in the
customer name, say — left two of every deck, two forms and two sheets, with no
way to tell which was current.

**Fixed:** the run now works out every name it would create and stops if the
folder already holds one of them, naming the clashes. `FAIL_IF_NAMES_EXIST =
false` opts out. Two template decks with the same file name are caught the same
way.

## 3. Curriculum mistakes surfaced as Forms API errors, mid-build

A module left with `topics: []`, a repeated topic, or two days sharing a name
would fail inside `buildQuestions_` — after the decks were copied and the form
created — with a message from the Forms API that does not say which entry is at
fault.

**Fixed:** `validateCurriculum_` runs before anything is written and reports the
exact location, e.g.
`CURRICULUM[1].modules[0] ("Image Library") lists "VM console" twice`.

## 4. No way to check the settings without committing to the run

**Added `previewTrainingKit`** — read-only. It resolves the folders, lists the
decks, works out every name, runs the validation, and logs the plan. It writes
nothing; a test asserts that by snapshotting the whole mock Drive before and
after.

This also made the checks reusable: `planKit_` is the shared read-only step that
both `previewTrainingKit` and `createTrainingKit` run first, which is what the
original's "check everything first" comment was reaching for.

## 5. Smaller fixes

- **A leftover empty `Sheet1`.** `SpreadsheetApp.create` makes a sheet with
  `Sheet1` in it; `setDestination` then adds `Form Responses 1` beside it.
  `removeEmptyDefaultSheet_` drops the empty one, and only if it is genuinely
  empty and not the last sheet.
- **`SpreadsheetApp.flush()`** after `setDestination`, before the file is moved
  and re-opened, so the new tab is visible to the code that follows.
- **The form's name separator was an accident.** Decks used `NAME_SEPARATOR`
  (`' – '`) but the form used a bare space. That was almost certainly intended —
  `ComputerTalk PCD Training Feedback` reads better than
  `ComputerTalk – PCD Training Feedback` — so the behaviour is unchanged, but it
  is now `FORM_NAME_SEPARATOR` rather than a hard-coded `' '`, so it is a choice
  instead of an inconsistency.
- **`"No slide decks found"` now says why.** Subfolders are not searched and
  Drive shortcuts are not followed, which is the usual cause of that error on a
  folder that visibly has decks in it. The message says so.
- **`createTrainingKit` returns what it made** (`{decks, form, responsesUrl,
  folder}`) as well as logging it.
- **`settings_(overrides)`.** The entry points take an optional overrides
  object. From the editor you still press Run and the constants at the top apply;
  the tests use it to drive the script with their own settings. This is the only
  change made purely for testability.

---

## Checked and left alone

- **`idFrom_`'s `/[-\w]{25,}/`.** It looked fragile, but no Google URL has a
  25-character run of `[-\w]` before the file ID — the host name is broken up by
  dots, and `spreadsheets` is only 12 characters. Verified against form, folder
  and spreadsheet URLs, with and without `?usp=sharing` and `#gid=0`, plus bare
  IDs. Test: *"idFrom_ accepts full URLs and bare ids"*.
- **Numeric-aware deck sorting.** `localeCompare(…, {numeric: true})` already
  orders `Day 2` before `Day 10`. Kept, and now tested.
- **Day grids are optional, the Trainer grid is required.** Correct as written: a
  required grid needs every row answered, which would trap anyone who missed a
  day. Both behaviours are pinned by tests so neither drifts.
- **Copying the master rather than building a form from scratch.** Right call —
  it is the only way to keep the header image and theme, which the Forms API
  cannot set.
- **The 6-minute execution limit.** Not worth engineering around for three decks.
  Documented in the README instead.
- **Partial failure.** Everything checkable is checked before the first write,
  but a Drive error mid-copy still leaves files behind. Apps Script has no
  transactions; documented as a known limit rather than papered over.

---

## What the kit produces, as pinned by the tests

With the shipped 3-day curriculum: **5 files** in the destination folder
(3 decks, 1 form, 1 responses sheet), and a form of **37 items** across
**6 pages**, including **11 rating grids** — one per module, plus Trainer &
Delivery.
