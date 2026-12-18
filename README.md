# Latch

Training tracker built on Google Sheets and Apps Script: log workouts, store
the latest values per (exercise, equipment) pair, and archive each session in a
weekly history.

Part of the **FrontDoor** project. The long-term, full-stack version of this
tool is [DeadBolt](https://github.com/DamienRemot/DeadBolt) (Flask + SQLite).

## How it works

The Google Sheet is the interface; the Apps Script macros do the work.

### Sheets

| Sheet | Role |
|---|---|
| `Séance` | The workout of the day. Title row: workout selector and timer (the time of the last workout of this kind is shown there as a grey/italic reminder). One row per exercise: exercise, equipment, unit, four reps/weight pairs, rest, comments. |
| `Programme` | The program: one row per workout, with its exercises in a single cell, its day of the week and the time of the last workout done. |
| `Liste Exercices` | The latest values of each (exercise, equipment) pair: one row per pair, same columns as the workout sheet. These values come back as grey/italic reminders. |
| `Exercices-Matériels` | The equipment catalog: one row per exercise, its equipments in columns. The first one is the default. |
| `Semaine N` | The history: each saved workout is stacked below the previous ones. Exercise and equipment are merged in one column, "Exercice (Matériel)". |

### Macros

- **Workout generation** (`generateWorkoutTable`): builds the workout sheet
  from the program. Each exercise gets its default equipment, a dropdown with
  all its equipments, and the reminders of that pair. The time of the last
  workout of this kind is shown as a reminder in the timer cell.
- **Equipment** (`fillEquipmentCell`, `addEquipmentToCatalog`): the dropdown
  accepts a value outside the list (with a warning). When the workout is saved,
  a new pair is added to the exercise list **and** to the equipment catalog: a
  new row for an unknown exercise, a new column ("Matériel N") when the row of
  the exercise is full.
- **Workout saving** (`saveWorkout`, from the custom menu): writes the latest
  values of each pair to the exercise list, updates the catalog, restyles the
  reminders, stores the time in the program sheet, archives the session in the
  history, and keeps the time in the timer cell as a grey/italic reminder.
- **History** (`archiveWorkoutToHistory`): stacks each saved session in the
  current history sheet and creates the missing weekly sheets
  (`getOrCreateHistorySheetForDate`). Exercise and equipment are merged in one
  column, displayed "exercise (equipment)". A time still in reminder style is
  never archived.
- **Formatting**: colors per day, borders and widths for the workout, program,
  exercise list, equipment catalog and history tables.
- **Triggers**: `onOpen` creates the menu and colors the sheets. `onEdit`
  reacts to edits on the workout sheet: a new workout regenerates the table, a
  new exercise on a row sets its default equipment, a new equipment reloads the
  reminders of the pair, and typing the time or editing a data cell removes the
  reminder style.

> Menus and buttons linked to scripts do not run in the Google Sheets mobile
> app, so some macros can only be launched from a computer.

## Repository layout

```
.clasp.json         clasp configuration (script ID, root directory)
.gitignore
README.md
src/                everything pushed to Apps Script
├── appsscript.json     project manifest
├── constants/          sheet names, table layout, per-sheet positions,
│                       colors, borders, displayed texts
├── actions/            generation, saving, catalog and history archive
├── formatting/         colors and table styles
└── triggers/           onOpen and onEdit
```

Apps Script has no module system: all files share one global scope, and
function and constant names must be unique across the project. Folders only
organize the code locally; in the web editor they appear as a path prefix in
the file name (e.g. `actions/saveWorkout`). Files are executed in the order of
the web editor: load order matters only for constants read at the top level of
a file, outside any function. Constants computed from other constants (e.g.
`STANDARD_COL_COUNT`) must stay in the same file as their sources.

## Conventions

### Code

- Code, comments and JSDoc are in English. Texts written in cells, menu
  labels and error messages are still in French (interface language to be
  decided).
- One file per main function, named after it (`camelCase`); its private
  helpers stay in the same file. Small related utilities are grouped by theme.
- Constants: `SCREAMING_SNAKE_CASE`, entity as prefix and type as suffix
  (`WORKOUT_TITLE_ROW`, `STANDARD_COL_COUNT`). Vocabulary: workout, program,
  exercise list, equipment list, history.
- Keys of `WORKOUT_COLOR_PALETTE` stay in French: they must match the workout
  titles written in the Sheet. Sheet names (`constants/sheetNames.js`) must
  match the tabs.
- A (exercise, equipment) pair is identified by a key (`exerciseKey`):
  `exercise | equipment`. The separator must not appear in any name. The
  history shows the pair as `exercise (equipment)`: display only, never read
  by the code.

### Exercise names

- A name describes the movement, not the equipment (equipment goes in its own
  column): "Développé couché", not "Développé couché (barre)".
- No comma (the program splits its exercise list on `, `), no parenthesis.
- Singular or plural as it is said in the gym: "du curl", "des dips".
- A French term is used when a common one exists (soulevé de terre); otherwise
  the anglicism is kept (curl, crunch, face pull). Borrowed names keep their
  English spelling.
- A movement that changes the muscle worked or the range is a different
  exercise (Curl incliné vs Curl debout, Barre au front vs California
  skullcrusher).

### Equipment

- An equipment is what changes the effort for the same load: machines, pulley
  stations, bar types. Things that do not (bench settings, grip, rope or bar
  attachment) go in the comments.
- The shortest label that tells the equipments of a row apart. The brand is
  written when it is what separates them (Matrix, Technogym).
- `/` means "no equipment" (read as empty by the code).
- The first equipment of a row is the default. A pair never done has empty
  reminders.
- Bars: **Barre longue** (long bar, olympic or not), **Barre courte** (EZ or
  short straight bar, considered interchangeable), **Barre H** (parallel
  grip). The Smith machine is grouped with bars and dumbbells.
- Glossary (always written the same way):

| Abbreviation | Meaning |
|---|---|
| PVV | poulies vis-à-vis |
| PH | poulie haute (fixed) |
| PR | poulie réglable (set as the exercise requires) |
| PA | poulie d'angle |
| TH / TV | tirage horizontal / vertical station |
| 8P | station 8 poulies |
| MP | station multi-postes |

### Loads

- Barbells and machines: total load, empty bar or machine included.
- Dumbbells: weight of one dumbbell.
- Bodyweight exercises (dips, pull-ups, floor crunch): added load only, 0 when
  none.
- Exception: Développé incliné / Machine Matrix: added load only (empty weight
  unknown).
- An exercise is counted in reps or in seconds, never both. For static
  exercises (gainage), seconds go in the reps columns.

## Setup

Requirements: Node.js, [clasp](https://github.com/google/clasp), and the
Google Apps Script API enabled at https://script.google.com/home/usersettings.

```bash
npm install -g @google/clasp
clasp login
git clone https://github.com/DamienRemot/Latch.git
cd Latch
```

`.clasp.json` already links the folder to the Apps Script project, and its
`rootDir` setting makes `clasp` push only the contents of `src/`.

## Workflow

```bash
# 1. edit the code in VS Code
clasp push           # send to Apps Script and test in the Sheet
git add .
git commit -m "..."
git push             # back up on GitHub
```

- `clasp push` updates the Apps Script project; `git push` updates GitHub.
  They are independent.
- If the code was edited in the web editor, run `clasp pull` **before**
  working locally, otherwise the next `clasp push` overwrites those changes.
- `clasp push` does not detect a file deletion or a move on its own: the old
  file stays in the web editor, which breaks the project (duplicate
  declarations). Delete it there by hand after pushing.
- Renaming a file: use `git mv`, and keep the content change in a separate
  commit so Git keeps the file history.

## Roadmap

1. Version and back up the macros (done).
2. Translate the code to English and reorganize the files (done).
3. Constants for numbers, texts, colors and borders (done).
4. Equipment catalog and (exercise, equipment) pairs (done).
5. Map the former exercise names to (exercise, equipment) pairs (done).
6. Time of the last workout as a reminder, merged exercise and equipment
   column in the history (done).
7. Decouple the logic from Google Sheets.
8. Migrate to DeadBolt, with a nutrition module.