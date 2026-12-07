# Tests

The skills hold what triggers them, how to install oxoffice and "start with `oxoffice <format> guide`": the guide,
its tested examples and every name it cites live in oxoffice, whose CI runs them against the build of each commit.
Two promises are left here, checked by `.github/workflows/ci.yml` against the oxoffice release the skills name as
their floor (`oxoffice>=X` in their Setup) and against the latest release on PyPI, on every push to `main`, every
pull request and every night:

| File | What |
| --- | --- |
| `check_install.py` | runs every way of installing oxoffice that `references/install.md` documents, as written (Git Bash substitutions on Windows), and checks `ox --version` and `oxpy` give the floor or a later version (a way that keeps an environment runs first with an older release, which it must raise); Linux, macOS, Windows (conda only where the runner has it, with a warning elsewhere) |
| `check_skills.py` | each `SKILL.md` is at most 4 KiB, its name is its folder, its description is under 800 characters, it sends the agent to `ox <format> guide`, the only page under `references/` is `install.md`, and the three bodies are one text once the words of their format are put back; `--commands` also runs every `ox ...` command a `SKILL.md` names: a `guide`, `limitations` or `python` call as written (a guide search that finds nothing fails), any other command path with `--help`, where each flag it names must appear |

Locally, in a new virtual environment (a few seconds for the skills, a few minutes for the install ways):

```bash
python tests/check_skills.py plugin/skills
pip install oxoffice==0.18.0            # the floor, or oxoffice, the latest
python tests/check_skills.py plugin/skills --commands
python tests/check_install.py plugin/skills   # installs through uv, pip, pixi and conda
```

`OX` gives the command behind `oxoffice` for `--commands` (default: the `oxoffice` on PATH): set it to a build of
oxoffice's `main` to check the skills against a release still to come.

A failure means one of three things: a release removed or renamed a command the skills name (say so in oxoffice, and
adapt the skills), the skills grew or drifted apart (move what was added to oxoffice's guide), or a documented install
way stopped working (fix `install.md`, or the release's packages).
