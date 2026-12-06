# Overlays

The published plugin (`plugin/`) installs nothing: its skills use the oxoffice already on the machine, and tell the
user how to install it when it is missing (`CLAUDE.md`, rule 7). An overlay is for a team that provisions oxoffice
for its people and distributes its own copy of the plugin, through a private marketplace or a mirror of this
repository.

| Overlay | What it changes in the copy |
| --- | --- |
| `auto-install` | each skill's Setup section and `references/install.md`: when oxoffice is missing, the agent fetches it through uv, pip, pixi or conda (`oxoffice>=0.17.0`), without asking |

```bash
python overlays/apply.py auto-install path/to/a/copy/of/plugin
```

`apply.py` replaces, in every `skills/*/SKILL.md` of the copy, the `## Setup, once per session` section by the
overlay's `setup.md` (`{skill}` becomes the skill's name), and every `references/install.md` by the overlay's. It
changes nothing else, gives the same files when applied twice, and fails before writing when a skill has no Setup
section or would pass 16 KiB. A mirror applies it after each copy of this repository's tree.

This repository's CI runs every way `auto-install/install.md` documents on Linux, macOS and Windows
(`tests/check_install.py`) and applies the overlay to a copy of the plugin (`tests/check_overlay.py`). Never apply
an overlay to `plugin/` itself: Anthropic's plugin directory refuses a plugin that downloads code at run time.
