"""Check what CLAUDE.md's rule 7 promises about installing oxoffice.

    python tests/check_overlay.py plugin overlays

- The published plugin installs nothing: no file under plugin/skills names a command that downloads or installs
  (a package manager's install or run, curl, wget). Anthropic's plugin directory refuses such a plugin.
- The auto-install overlay applies to a copy of the plugin: every SKILL.md gets the overlay's Setup with the skill's
  own name, every references/install.md is the overlay's, nothing else changes, each SKILL.md stays under 16 KiB,
  and applying it a second time changes nothing.
"""

import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

PLUGIN, OVERLAYS = Path(sys.argv[1]).resolve(), Path(sys.argv[2]).resolve()
DOWNLOADS = re.compile(
    r"\buvx\b|\buv (run|pip|add|tool (install|run))\b|\bpip3? install\b|\bpipx\b|\bpixi (exec|add|global install)\b"
    r"|\bconda (create|install)\b|\b(curl|wget|npx|bunx)\b|\birm \b|Invoke-WebRequest")


def tree(root):
    return {p.relative_to(root).as_posix(): p.read_bytes() for p in sorted(root.rglob("*")) if p.is_file()}


def main():
    failures = []
    for path in sorted((PLUGIN / "skills").rglob("*.md")):
        for number, line in enumerate(path.read_text(encoding="utf-8").splitlines(), 1):
            if DOWNLOADS.search(line):
                failures.append(f"{path.relative_to(PLUGIN)}:{number}: a command that downloads or installs: {line.strip()[:100]}")
    skills = sorted(p.parent.name for p in PLUGIN.glob("skills/*/SKILL.md"))
    with tempfile.TemporaryDirectory() as work:
        copy = Path(work) / "plugin"
        shutil.copytree(PLUGIN, copy)
        before = tree(copy)
        apply = [sys.executable, str(OVERLAYS / "apply.py"), "auto-install", str(copy)]
        subprocess.run(apply, check=True)
        after = tree(copy)
        subprocess.run(apply, check=True)
        if tree(copy) != after:
            failures.append("applying the overlay a second time changed the files")
        expected = {f"skills/{s}/{name}" for s in skills for name in ("SKILL.md", "references/install.md")}
        changed = {name for name in before.keys() | after.keys() if before.get(name) != after.get(name)}
        if changed != expected:
            failures.append(f"the overlay changed {sorted(changed)}, expected {sorted(expected)}")
        install = (OVERLAYS / "auto-install" / "install.md").read_bytes()
        for skill in skills:
            text = after[f"skills/{skill}/SKILL.md"].decode("utf-8")
            if "uvx" not in text or f"the built-in `{skill}` skill" not in text or "{skill}" in text:
                failures.append(f"{skill}: SKILL.md does not hold the overlay's Setup with its own name")
            if len(after[f"skills/{skill}/SKILL.md"]) >= 16 * 1024:
                failures.append(f"{skill}: SKILL.md is over 16 KiB with the overlay")
            if after[f"skills/{skill}/references/install.md"] != install:
                failures.append(f"{skill}: references/install.md is not the overlay's")
    for failure in failures:
        print(failure)
    print(f"{len(skills)} skills: the plugin installs nothing, the auto-install overlay applies" if not failures
          else f"{len(failures)} failures")
    sys.exit(1 if failures else 0)


if __name__ == "__main__":
    main()
