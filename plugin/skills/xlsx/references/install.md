# Running oxoffice

oxoffice is a prerequisite of the skills, 0.17.0 or later (they are written and checked with 0.17.0). The skills
install nothing: they find the oxoffice already on the machine, and when it is missing or older they tell the user
how to install it ([install instructions](https://github.com/oxoffice-dev/oxoffice#-install)) and do the task with
the built-in skill meanwhile. Installing or upgrading it is the user's call, never the agent's.

Every channel carries the same build and the `oxoffice` command; the Python channels (PyPI, conda) also carry the
`oxoffice` package (`oxoffice.docx`, `oxoffice.pptx`, `oxoffice.xlsx`), a standalone binary from a release does
not. Each way below defines two shell functions, `ox` (the command) and `oxpy` (a Python that imports oxoffice), to
define again at the start of every shell command: functions behave the same in bash and zsh, and a path with spaces
stays one word inside them. `oxpy` sets `PYTHONUTF8=1` so that files and pipes are read and written in UTF-8 on
Windows too. Take the first way whose `ox --version` and `oxpy -c "import oxoffice; print(oxoffice.__version__)"`
both print 0.17.0 or later.

1. **On PATH**, the command and a `python3` that imports the package (pip in the active environment, an activated
   virtual or conda environment):

   ```bash
   ox() { oxoffice "$@"; }; oxpy() { PYTHONUTF8=1 python3 "$@"; }
   ```

   The package without its command on PATH: `ox() { python3 -m oxoffice "$@"; }`.

2. **uv tool**: the command is on PATH, its Python is in uv's folder of tools:

   ```bash
   ox() { oxoffice "$@"; }; oxpy() { PYTHONUTF8=1 "$(uv tool dir)/oxoffice/bin/python" "$@"; }
   ```

3. **pixi global**: the Python is in pixi's environment of that name (`python -m oxoffice` rather than the launcher
   on PATH, which older conda packages lack on Windows):

   ```bash
   ox() { "${PIXI_HOME:-$HOME/.pixi}/envs/oxoffice/bin/python" -m oxoffice "$@"; }
   oxpy() { PYTHONUTF8=1 "${PIXI_HOME:-$HOME/.pixi}/envs/oxoffice/bin/python" "$@"; }
   ```

4. **Only the command** (a standalone binary from a release): `ox() { oxoffice "$@"; }` and no `oxpy`. Do with the
   CLI what it can do; for a step that needs Python, tell the user that the Python package is missing.

**Windows**, in Git Bash: `python` (or `py -3`) for `python3`; `Scripts` for `bin` in 2; `/python` for
`/bin/python` in 3.

The wheels on PyPI carry attestations, the conda packages are published through prefix.dev's trusted
publishing. A file downloaded by hand from a
[release](https://github.com/oxoffice-dev/oxoffice/releases) is checked with:

```bash
sha256sum -c SHA256SUMS --ignore-missing
gh attestation verify <file> --repo oxoffice-dev/oxoffice
```

The references cite what 0.17.0 has. A later version keeps it as long as oxoffice's API stays stable, but may
differ: when a cited command or name fails, check it with `ox <docx|pptx|xlsx> <command> --help`, a Python name in the
type stubs, and give `ox --version` with any report of a bug, which may come from that version.
