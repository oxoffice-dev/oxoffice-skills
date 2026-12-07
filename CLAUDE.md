# CLAUDE.md

A Claude plugin (`oxoffice`) with three auto-loading skills, `docx`, `pptx` and `xlsx`, that make agents use the
[oxoffice](https://github.com/oxoffice-dev/oxoffice) CLI and Python package for every Word, PowerPoint and Excel task.
Public repository: nothing specific to a company, a project or a person goes in here.

## Map

- `plugin/`: what users install. Manifest (`.claude-plugin/plugin.json`), skills, icon and README pictures.
- `plugin/skills/<name>/SKILL.md`: what an agent reads first, about 3 kB (`tests/check_skills.py` caps it at 4 KiB):
  the description that triggers it (under 800 characters), why oxoffice can be trusted, the Setup (the order in
  which it finds or installs oxoffice) and "run `ox <name> guide` first". The three bodies are one text with the
  words of their format. `references/install.md` (the same in the three) is the only other page.
- What to call, the rules that prevent damage, the traps, the examples and the recipes live in oxoffice: its guide
  (`oxoffice <format> guide`, under `crates/oxoffice-<format>-cli/guide/`), its docstrings (`oxoffice <format> api`)
  and its `--help`, tested by its CI against the build of each commit (its
  `specs/2026-12-06-agent-guide-in-the-tool.md`).
- `tests/`: the checks of the skills and of the install ways (`tests/README.md`), run by `.github/workflows/ci.yml`.
- `.claude-plugin/marketplace.json`: the marketplace entry. `RELEASE.md`: how a version is published.

## Rules

1. The skills name one oxoffice release as their floor, in their Setup (`oxoffice>=0.18.0`), and take any later
   one: the guide an agent reads is the one of the version it runs, so a new oxoffice release needs no new plugin.
   Raise the floor only when the skills start naming something an older release lacks: that changes every place
   that names it (`grep -rn '0\.18\.0' plugin README.md PRIVACY.md CLAUDE.md tests/README.md`, the current floor),
   then publishing per `RELEASE.md`. They hold no script: what an agent needs belongs in oxoffice (its
   `specs/2026-11-20-skill-helpers-in-the-library.md`).
2. No build here. CI checks the text of the skills, runs every command a `SKILL.md` names against the floor and the
   latest release, and installs oxoffice by every way `install.md` documents on Linux, macOS and Windows (conda
   where the runner has it), on each push, pull request and night (`tests/README.md` says how to run it locally).
   Run it before pushing a change to the skills.
3. Nothing about how to use oxoffice is written here: a task, a call, a trap, a rule or an example goes to oxoffice's
   guide, a docstring or a help text (its `CLAUDE.md` rule 3; a trap is designed away first, its rule 11), where its
   CI checks it against the code. A skill changes for what triggers it, how oxoffice is installed, or the commands
   that lead to the guide. Known limits come from `oxoffice limitations docx|pptx|xlsx`.
4. Conventional commits, lowercase subject. Never commit or push unless asked. No attribution lines.
5. Never leave a document open in Word, PowerPoint or another GUI app.
