# Tests

The skills are documentation and examples. Two promises are checked by `.github/workflows/ci.yml`, against the
oxoffice release the skills were written with, their floor ("X or later" in their Setup), and against the latest
release on PyPI (an oxoffice change that breaks an example shows here once released), on every push to `main`,
every pull request and every night:

| File | What |
| --- | --- |
| `check_install.py` | runs, as written (Git Bash substitutions on Windows), every way `references/install.md` finds an installed oxoffice (after installing the floor that way itself: the plugin installs nothing) and every way `overlays/auto-install/install.md` installs it, and checks `ox --version` and `oxpy` give the floor or a later version; Linux, macOS, Windows (conda only where the runner has it, with a warning elsewhere) |
| `check_overlay.py` | checks that no file of `plugin/skills` names a command that downloads or installs, and that the auto-install overlay applies to a copy of the plugin (each Setup and `install.md` replaced, nothing else, under 16 KiB, the same when applied twice) |
| `make_fixtures.py` | writes the inputs of the examples: `report.docx`, `deck.pptx`, `budget.xlsx`, `ledger.xlsx` (the budget on one sheet, with a validation, a conditional format, a running balance and row heights: the recipes' workbook), `Aileron-Regular.ttf`, `photo.png` |
| `fixtures/make_fixture_{docx,pptx,xlsx}.py` | the synthetic report, deck and budget workbook, the first two with the traits of files saved by Word and Google Docs, the last as XlsxWriter writes it |
| `run_examples.py` | runs every python and bash block of each skill's `references/examples.md`, in order, or `--jobs N` at a time, then, in a second folder (`<work>/<skill>-skill`), in order, the blocks of the `## Core calls` and `## Recipes` sections of `SKILL.md` and of `references/recipes.md` (a recipe may replace its input) |
| `check_outputs.py` | checks the files the examples and the recipes wrote |
| `check_names.py` | checks that every function, keyword, attribute, command and flag the skills cite exists, and that every section a page names by its title (`` `cli.md`, "Output shapes" ``) is there; `--coverage` (before a release, not in CI) also fails on the public names of the installed oxoffice that no skill gives |

Locally, in a new virtual environment (about 20 seconds for the examples, a few minutes for the install ways):

```bash
pip install --require-hashes -r tests/requirements.txt
pip install oxoffice==0.17.0            # the floor (or oxoffice, the latest), in a second call: the first checks hashes
python tests/make_fixtures.py /tmp/skills/fixtures
python tests/run_examples.py --jobs 4 --skills plugin/skills --fixtures /tmp/skills/fixtures --work /tmp/skills
python tests/check_outputs.py /tmp/skills
python tests/check_names.py plugin/skills
python tests/check_overlay.py plugin overlays
python tests/check_install.py plugin/skills overlays/auto-install   # installs through uv, pip, pixi and conda
```

`run_examples.py` runs each skill's examples in one fresh folder that starts with the fixtures. With `--jobs`, a block starts
once every earlier block that names one of its files is done; any failure, or a block that changed a fixture, runs
the skill again in order in a fresh folder, and only that run counts. Each block's code and output are in
`<work>/<skill>/_blockNN.log` (`<skill>-skill` for the core calls and recipes), uploaded by the job when it fails. `OX` and `PY` give the commands behind `ox` and
`oxpy` (default: the `oxoffice` on PATH and this Python): set them to a way of the Setup to run the examples
through it.

A failure means one of three things: the release broke what the skills promise (say so in oxoffice, and adapt the
skills), the skills cite something that does not exist (fix the skills), or a documented install way stopped
working (fix `install.md`, or the release's packages). `check_outputs.py` knows what each example writes: an example
whose output changes changes it too. `check_names.py` matches a method name against every class of both packages,
and an attribute against every word of their sources: it catches a name that no longer exists anywhere, not one moved
to another class.

`requirements.txt` is compiled from `requirements.in` with hashes: `uv pip compile --universal --python-version 3.12
--generate-hashes tests/requirements.in -o tests/requirements.txt`.
