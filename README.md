# Latch

Training tracker built on Google Sheets and Apps Script: log workouts, store
the latest values per exercise, and archive each session in a weekly history.

Part of the **FrontDoor** project. The long-term, full-stack version of this
tool is [DeadBolt](https://github.com/DamienRemot/DeadBolt) (Flask + SQLite).

## How it works

The Google Sheet is the interface; the Apps Script macros do the work:

- **Workout generation**: builds the session sheet from the exercise list.
- **Workout saving** (`enregistrerSeance`): writes each exercise's latest
  values to the exercise list, archives the session in the weekly history,
  and resets the timer cell.
- **Weekly archive**: stores each saved session in the weekly history.
- **Formatting**: borders and colors for the session and exercise tables.
- **Triggers**: hooks that run the macros from the sheet.

> Menus and buttons linked to scripts do not run in the Google Sheets mobile
> app, so some macros can only be launched from a computer.

## Repository layout

```
.clasp.json         clasp configuration (script ID, root directory)
.gitignore
README.md
src/                everything pushed to Apps Script
├── appsscript.json     project manifest
├── config/             constants
├── actions/            session generation, saving and weekly archive
├── formatting/         table formatting and coloring
└── triggers/           trigger handlers
```

Apps Script has no module system: all files share one global scope, and
function and constant names must be unique across the project. Folders only
organize the code locally; in the web editor they appear as a path prefix in
the file name (e.g. `actions/EnregistrementSeance`). Load order matters only
for constants read at the top level of a file, outside any function.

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
- `clasp push` does not detect a file deletion on its own: if a file is
  removed locally, change another file as well, or delete it in the web editor.

## Roadmap

1. Version and back up the macros (done).
2. Decouple the logic from Google Sheets.
3. Migrate to DeadBolt, with a nutrition module.