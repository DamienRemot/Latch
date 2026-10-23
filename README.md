# Latch

Training tracker built on Google Sheets and Apps Script: log workouts, store
the latest values per exercise, and archive each session in a weekly history.

Part of the **FrontDoor** project. The long-term, full-stack version of this
tool is [DeadBolt](https://github.com/DamienRemot/DeadBolt) (Flask + SQLite).

## How it works

The Google Sheet is the interface; the Apps Script macros do the work:

- **Workout generation** (`generateWorkoutTable`): builds the workout sheet
  from the program, pre-filled with the latest values of each exercise.
  Triggered when the workout of the day changes; a single row is regenerated
  when its exercise changes (`regenerateRowFromExerciseList`).
- **Workout saving** (`saveWorkout`, from the custom menu): writes each
  exercise's latest values to the exercise list, restyles the reminders,
  archives the session in the history, and resets the timer cell.
- **History** (`archiveWorkoutToHistory`): stacks each saved session in the
  current history sheet ("Semaine N") and creates the missing weekly sheets
  (`getOrCreateHistorySheetForDate`).
- **Formatting**: colors per day and borders for the workout, program,
  exercise list and history tables.
- **Triggers**: `onOpen` creates the menu and colors the sheets; `onEdit`
  reacts to edits on the workout sheet.

> Menus and buttons linked to scripts do not run in the Google Sheets mobile
> app, so some macros can only be launched from a computer.

## Repository layout

```
.clasp.json         clasp configuration (script ID, root directory)
.gitignore
README.md
src/                everything pushed to Apps Script
├── appsscript.json     project manifest
├── constants/          sheet names, table layout, per-sheet positions, color palette
├── actions/            workout generation, saving and history archive
├── formatting/         colors and table styles
└── triggers/           onOpen and onEdit
```

Apps Script has no module system: all files share one global scope, and
function and constant names must be unique across the project. Folders only
organize the code locally; in the web editor they appear as a path prefix in
the file name (e.g. `actions/saveWorkout`). Load order matters only for
constants read at the top level of a file, outside any function. Constants
computed from other constants (e.g. `STANDARD_COL_COUNT`) must stay in the
same file as their sources.

## Conventions

- Code, comments and JSDoc are in English. Texts written in cells, menu
  labels and error messages are still in French (interface language to be
  decided).
- One file per main function, named after it (`camelCase`); its private
  helpers stay in the same file. Small related utilities are grouped by theme.
- Constants: `SCREAMING_SNAKE_CASE`, entity as prefix and type as suffix
  (`WORKOUT_TITLE_ROW`, `STANDARD_COL_COUNT`). Vocabulary: workout, program,
  exercise list, history.
- Keys of `WORKOUT_COLOR_PALETTE` stay in French: they must match the workout
  titles written in the Sheet.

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
3. Decouple the logic from Google Sheets.
4. Migrate to DeadBolt, with a nutrition module.