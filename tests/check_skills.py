"""What the three skills hold, now that the guide lives in oxoffice (`oxoffice <format> guide`).

    python tests/check_skills.py SKILLS_DIR              # the text alone, no oxoffice needed
    python tests/check_skills.py SKILLS_DIR --commands   # also: every command a SKILL.md names runs

The text: each SKILL.md is small (at most SIZE bytes, front matter included), its `name` is its folder, its
description is under 800 characters and names its format, it sends the agent to `ox <format> guide`, every
`references/` page it names exists and `references/` holds `install.md` alone; the three bodies are one text, the
same once the format's words are put back (one skill in three copies, each triggered by its own description).

`--commands`: every `ox ...` or `oxoffice ...` a SKILL.md names in a code span or a fenced block (up to the first
word in capitals, a placeholder such as WORD) runs with the oxoffice on PATH, or the command in the OX environment
variable: a command path with `--help`, a `guide` call as written (its page or its words must be found). Each flag
it names must be in that command's help.
"""
import os
import re
import shlex
import subprocess
import sys
from pathlib import Path

SKILLS = Path(sys.argv[1]).resolve()
COMMANDS = "--commands" in sys.argv[2:]
OX = shlex.split(os.environ.get("OX", "oxoffice"))
SIZE = 4096
# The words of each format in the common body, longest first.
WORDS = {"docx": ("Word documents", "Word", "docx"), "pptx": ("PowerPoint decks", "PowerPoint", "pptx"),
         "xlsx": ("Excel workbooks", "Excel", "xlsx")}
problems = []


def split(path):
    """(front matter as a dict, body) of a SKILL.md."""
    text = path.read_text(encoding="utf-8")
    m = re.match(r"---\n(.*?)\n---\n(.*)", text, re.S)
    if not m:
        problems.append(f"{path}: no front matter")
        return {}, text
    meta = {}
    for line in m.group(1).splitlines():
        key, _, value = line.partition(":")
        meta[key.strip()] = value.strip().strip('"')
    return meta, m.group(2)


def check_text():
    bodies = {}
    for fmt, words in WORDS.items():
        path = SKILLS / fmt / "SKILL.md"
        size = len(path.read_bytes())
        if size > SIZE:
            problems.append(f"{fmt}/SKILL.md: {size} bytes, more than {SIZE}: what to call belongs in oxoffice's guide")
        meta, body = split(path)
        if meta.get("name") != fmt:
            problems.append(f"{fmt}/SKILL.md: name {meta.get('name')!r}, expected {fmt!r}")
        description = meta.get("description", "")
        if not 0 < len(description) < 800 or f".{fmt}" not in description:
            problems.append(f"{fmt}/SKILL.md: the description is {len(description)} characters or does not name .{fmt}")
        if f"`ox {fmt} guide`" not in body:
            problems.append(f"{fmt}/SKILL.md: does not send the agent to `ox {fmt} guide`")
        for page in sorted(set(re.findall(r"references/([\w.-]+)", body))):
            if not (SKILLS / fmt / "references" / page).is_file():
                problems.append(f"{fmt}/SKILL.md: names references/{page}, which does not exist")
        pages = sorted(p.name for p in (SKILLS / fmt / "references").iterdir() if not p.name.startswith("."))
        if pages != ["install.md"]:
            problems.append(f"{fmt}/references: {pages}, expected install.md alone (the rest is in the guide)")
        for i, word in enumerate(words):
            body = body.replace(word, f"<{i}>")
        bodies[fmt] = body
    first, *others = WORDS
    for fmt in others:
        if bodies[fmt] != bodies[first]:
            problems.append(f"{fmt}/SKILL.md and {first}/SKILL.md differ beyond the words of their format:")
            a, b = bodies[first].splitlines(), bodies[fmt].splitlines()
            problems.extend(f"  {first}: {x}\n  {fmt}: {y}" for x, y in zip(a, b) if x != y)


def cited():
    """(skill, command words) of every `ox ...` or `oxoffice ...` a SKILL.md names, up to a placeholder."""
    out = set()
    for fmt in WORDS:
        text = (SKILLS / fmt / "SKILL.md").read_text(encoding="utf-8")
        spans = re.findall(r"`([^`\n]+)`", re.sub(r"^```.*?^```", "", text, flags=re.S | re.M))
        spans += [line for block in re.findall(r"^```\w*\n(.*?)^```", text, re.S | re.M) for line in block.splitlines()]
        for span in spans:
            for m in re.finditer(r"(?<![\w-])(?:ox|oxoffice)((?: (?:[a-z][\w-]*|--?[a-z][\w-]*))+)", span):
                out.add((fmt, tuple(m.group(1).split())))
    return sorted(out)


# Calls whose output is the point run as written: a guide page or search (one that finds nothing fails), the
# limitations, `python`, a bare flag (`--version`). Any other command path is asked for its help, where each flag
# the skill names must appear.
AS_WRITTEN = {"limitations", "python"}


def run(args):
    proc = subprocess.run(OX + list(args), capture_output=True, text=True, encoding="utf-8", errors="replace")
    return proc.returncode, proc.stdout + proc.stderr


def check_commands():
    found = cited()
    code, version = run(["--version"])
    print(f"{' '.join(OX)}: {version.strip()}, {len(found)} commands named")
    for fmt, words in found:
        path = [w for w in words if not w.startswith("-")]
        flags = [w for w in words if w.startswith("-")]
        if not path or path[0] in AS_WRITTEN or path[1:2] == ["guide"]:
            code, out = run(words)
            if code != 0 or not out.strip() or re.search(r"^No section of the \w+ guide matches", out, re.M):
                problems.append(f"{fmt}/SKILL.md: `oxoffice {' '.join(words)}` fails or finds nothing: {out.strip()[-300:]}")
                continue
        else:
            code, out = run(path + ["--help"])
            if code != 0:
                problems.append(f"{fmt}/SKILL.md: `oxoffice {' '.join(path)} --help` fails: {out.strip()[-300:]}")
                continue
            for flag in flags:
                if flag != "--help" and not re.search(rf"(?<![\w-]){re.escape(flag)}(?![\w-])", out):
                    problems.append(f"{fmt}/SKILL.md: `oxoffice {' '.join(path)}` has no {flag}")
        print(f"  ok  oxoffice {' '.join(words)}")


def main():
    check_text()
    if COMMANDS:
        check_commands()
    if problems:
        print("\n".join(problems))
        sys.exit(1)
    print("the skills are what they should be" + (", and every command they name runs" if COMMANDS else ""))


if __name__ == "__main__":
    main()
