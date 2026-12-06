# CLAUDE.md

A Claude plugin (`oxoffice`) with three auto-loading skills, `docx`, `pptx` and `xlsx`, that make agents use the
[oxoffice](https://github.com/oxoffice-dev/oxoffice) CLI and Python package for every Word, PowerPoint and Excel task.
Public repository: nothing specific to a company, a project or a person goes in here.

## Map

- `plugin/`: what users install. Manifest (`.claude-plugin/plugin.json`), skills, icon and README pictures.
- `plugin/skills/<name>/SKILL.md`: what an agent reads first, with the order in which it finds oxoffice. Keep it
  under 16 KiB and its description under 800 characters. It holds what an agent must see before acting: Setup, about
  ten core calls, the damage rules, the recipes (the code inline while it is short, else a line each and the code in
  `references/recipes.md`). Details go to `references/`: `operations.md` (the
  table of tasks), `cli.md` (with "Output shapes"), `python-api.md`, `recipes.md`, `examples.md`, `install.md`, and
  `interop.md` for docx and pptx.
- `plugin/skills/<name>/references/examples.md` and `recipes.md`, and the `## Core calls` and `## Recipes` of `SKILL.md`: the code
  that this repository's CI runs (below).
- `tests/`: the checks of the examples and of the install ways (`tests/README.md`), run by `.github/workflows/ci.yml`.
- `.claude-plugin/marketplace.json`: the marketplace entry. `RELEASE.md`: how a version is published.

## Rules

1. The skills are written and checked with one oxoffice release, the version their Setup pins (`oxoffice==0.17.0`,
   also the floor for an oxoffice already installed, which may be later). Nothing is downloaded without the user's
   yes, and every download fetches exactly that version, never a range (Anthropic's plugin directory refuses a
   plugin that fetches code that can change after its review). CI runs the examples against the pinned version and
   the latest release. A new oxoffice release that the skills should fetch means a new plugin version: move the pin
   everywhere it is named (`grep -rn '0\.17\.0' plugin README.md PRIVACY.md CLAUDE.md tests/README.md`, the current
   pin), check every command, flag and Python name the skills cite, then publish per `RELEASE.md`. They hold no script: what an agent needs belongs in oxoffice (its `specs/2026-11-20-skill-helpers-in-the-library.md`).
2. No build here. The examples are the contract with oxoffice: this repository's CI runs every block of every
   `examples.md` and `recipes.md`, and of each `## Core calls` and `## Recipes`, against the pinned version and the latest release, checks that every name the skills cite exists, and
   installs oxoffice by every way `install.md` documents on Linux, macOS and Windows (conda where the runner has it), on
   each push, pull request and night
   (`tests/README.md` says how to run it locally). Run it before pushing a change to the skills.
3. An example reads `report.docx`, `deck.pptx` or `budget.xlsx` (the recipes `ledger.xlsx`) and writes new files; `ox` is the CLI, `oxpy` the Python (shell
   functions, which work in bash and zsh), and blocks run in order in one folder. Known limits come from
   `oxoffice limitations docx|pptx|xlsx`, not from a page here.
4. Conventional commits, lowercase subject. Never commit or push unless asked. No attribution lines.
5. Never leave a document open in Word, PowerPoint or another GUI app.
6. A trap (a surprise in the API: a value accepted and ignored, an order that matters, a misleading default) is
   designed away in oxoffice before it is labelled here (oxoffice `CLAUDE.md` rule 11). Before a skill gains a trap
   or a warning, ask whether oxoffice can remove it; if so, fix it there first. When the fix waits, link the oxoffice
   issue that asks for it, or open one if none exists. Traps that come from how Word, PowerPoint, Excel or the file
   format behave need no issue. The skill note goes when the pinned release carries the fix.
