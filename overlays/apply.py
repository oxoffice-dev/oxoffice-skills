"""Apply an overlay to a copy of the plugin: replace the Setup section of every SKILL.md, and every
references/install.md, with the overlay's.

    python overlays/apply.py auto-install path/to/a/copy/of/plugin

The published plugin installs nothing (CLAUDE.md, rule 7). An overlay is for a team that provisions oxoffice for its
people and distributes its own copy of the plugin: `auto-install` makes the skills fetch oxoffice through a package
manager, without asking, when it is missing. `{skill}` in the overlay's setup.md becomes the skill's name. Applying
it twice gives the same files; a SKILL.md without exactly one Setup section, or over 16 KiB afterwards, fails the
run before anything is written.
"""

import re
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
SECTION = re.compile(r"^## Setup, once per session\n.*?(?=^## )", re.S | re.M)
LIMIT = 16 * 1024


def main():
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    overlay, plugin = HERE / sys.argv[1], Path(sys.argv[2])
    setup = (overlay / "setup.md").read_text(encoding="utf-8").rstrip("\n") + "\n\n"
    install = (overlay / "install.md").read_text(encoding="utf-8")
    assert setup.startswith("## Setup, once per session\n"), f"{overlay / 'setup.md'}: it must start with the Setup heading"
    skills = sorted(plugin.glob("skills/*/SKILL.md"))
    assert skills, f"no skill under {plugin}"
    written = {}
    for path in skills:
        text = path.read_text(encoding="utf-8")
        found = SECTION.findall(text)
        assert len(found) == 1, f"{path}: {len(found)} Setup sections, expected one"
        new = SECTION.sub(lambda _: setup.replace("{skill}", path.parent.name), text)
        size = len(new.encode("utf-8"))
        assert size < LIMIT, f"{path}: {size} bytes with the overlay, the limit is {LIMIT}"
        written[path] = new
        written[path.parent / "references" / "install.md"] = install
    for path, text in written.items():
        path.write_text(text, encoding="utf-8", newline="\n")
    print(f"{sys.argv[1]}: {len(skills)} skills under {plugin}")


if __name__ == "__main__":
    main()
