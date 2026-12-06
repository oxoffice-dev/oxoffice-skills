## Setup, once per session

Needs **oxoffice** 0.17.0 or later: the one installed, else through a package manager, without asking; take the
first way that works. Each defines two shell functions (bash, zsh), `ox` (the CLI) and `oxpy` (a Python with
oxoffice); shell state is lost between tool calls: define them first.

1. **Already installed**: `oxoffice --version` and `python3 -c "import oxoffice; print(oxoffice.__version__)"`
   both print 0.17.0 or later: `ox() { oxoffice "$@"; }; oxpy() { PYTHONUTF8=1 python3 "$@"; }`. Older: leave it.
2. **uv**: `ox() { uvx --python '>=3.10' --from 'oxoffice>=0.17.0' oxoffice "$@"; }`,
   `oxpy() { PYTHONUTF8=1 uv run --no-project --python '>=3.10' --with 'oxoffice>=0.17.0' python "$@"; }`.
3. **pip in a virtual environment of its own, pixi, conda, Windows**: `references/install.md`.
4. **None works**: tell the user in one line that oxoffice is missing and how to install it (official ways:
   https://github.com/oxoffice-dev/oxoffice#-install), then do the task with the built-in `{skill}` skill.

Home full or read-only ("No space left on device", "Read-only file system")? Before the functions, in every call:
`export UV_CACHE_DIR=/tmp/uv-cache UV_TOOL_DIR=/tmp/uv-tools UV_PYTHON_INSTALL_DIR=/tmp/uv-python
XDG_DATA_HOME=/tmp/xdg-data XDG_CACHE_HOME=/tmp/xdg-cache` (the last one is for the pip way).
