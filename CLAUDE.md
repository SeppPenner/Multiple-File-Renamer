# Project rules for Claude

## What this is

Multiple File Renamer is a Windows desktop tool that renames many files at once. It is written in
Visual Basic 6 and ships a German and an English user interface. `README.md` is the user
documentation, with screenshots.

- `Multiple File Renamer-Projekt/`: the VB6 project. `MultipleFileRenamer.vbp` is the project file,
  `Form1`/`Form2`/`Form3` the forms, plus the icons, the `Language.ini`, the German and English
  manuals (`Manual_GER`, `Manual_ENG`) and a built `MultipleFileRenamer.exe`.
- `Multiple File Renamer-Package/`: the VB6 Package and Deployment Wizard output.

## Building and running

This builds only with the Visual Basic 6 IDE on Windows, there is no modern toolchain for it. It
cannot be built or run on this machine, so a code change here is reviewed by reading, not by a build.

## Known quirks

- **Build and setup output is checked in**, as are the binary manuals (`.docx`, `.pdf`). That is the
  existing state, leave them unless the task is to rebuild them.
- **The user interface is bilingual** through `Language.ini`. A label change has to be made for both
  languages, the German text there is expected and correct.
- **The sources and some comments are German.** That is the original VB6 style, do not translate or
  rename existing code. New commit messages still follow the English rule below.

## Releasing

1. Make the change.
2. Add an entry at the top of `Changelog.md` in the existing format:
   `* **Version 1.0.2.0 (2026-12-18)** : Short description.`
3. Commit that.
4. Tag the commit with the plain version number, no `v` prefix (`1.0.2`, `1.0.1`, ...). The existing
   tags are lightweight tags, create new ones the same way.
5. Push the commits and the tag.

## Git

- **Never amend a commit.** No `git commit --amend`, not for a typo in the message, not to add a
  forgotten file, not even when the commit is still local. Write a follow-up commit instead. The
  release tags sit on exact commits, so rewriting history moves the ground under a tag. Keep the
  history append-only.

## Writing style

- Commit messages are written **in English only**: short, precise subject line, explanatory body
  when needed.
- Code comments and comments in project or configuration files are **English**, regardless of the
  language used in the conversation.
- **No em dashes or en dashes**, neither in prose, commit messages, code comments nor documentation.
  Use a regular hyphen, comma, colon, parentheses or a separate sentence.
- German texts (documentation, chat replies) always use real umlauts and ß, never ASCII
  transliterations such as `ae`, `oe`, `ue` or `ss`. Identifiers, file names and configuration keys
  stay unchanged where umlauts are technically undesirable.
