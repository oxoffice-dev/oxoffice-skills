# Publishing a version

The plugin is published from `main` through the marketplace of this repository
(`/plugin marketplace add oxoffice-dev/oxoffice-skills`). Versions are dates, `YYYY.M.D` (`2026.11.21`), and a
second one on the same day adds a number (`2026.11.21.2`). The oxoffice version the skills run is named in their
Setup and in the README, not in the plugin version. Each oxoffice release the skills should fetch means a new
plugin version: the skills pin one exact release (`CLAUDE.md`, rule 1). Once published, a version is picked up by
the plugin directory from `main`; before the plugin is first listed, select "Submit latest version" on its
submission page.

## Before

- [ ] The oxoffice release the skills pin is out: PyPI `oxoffice==X`, prefix.dev `hadim/oxoffice`.
      `uvx --from oxoffice==X oxoffice --version` prints it.
- [ ] The skills cite only what that release has, and pin the same version everywhere, with no range in a command
      that downloads (`grep -rn 'oxoffice[>=]=' plugin README.md` gives only `oxoffice==X`).
- [ ] Nothing in `plugin/` downloads or runs code without the user's yes (the directory's security scan refuses it).
- [ ] This repository's CI is green on the release head (`gh run list -w ci.yml -L 1`): every example against the
      pinned version and the latest release from PyPI, every cited name, and every install way of `install.md` on Linux,
      macOS and Windows (conda where the runner has it: its job log warns where not).
- [ ] Nothing of that release is missing from the skills: with it installed, `python tests/check_names.py
      plugin/skills --coverage` gives no gap (a public class, property, method or CLI command no skill names). Not
      run by CI: a step of this checklist, which oxoffice's release procedure (its `docs/RELEASE.md`) also asks for.
- [ ] `claude plugin validate .` and `claude plugin validate plugin` pass.
- [ ] Each `SKILL.md` is under 16 KiB, each description under 800 characters.

## Steps

1. Set `version` in `plugin/.claude-plugin/plugin.json` to the date.
2. Merge into `main` (squash, a conventional title). The first time only: create `main` at the first commit of
   `wip/port-skills`, open the pull request from `wip/port-skills` into it, make `main` the default branch after
   the merge, then delete `wip/port-skills`.
3. Tag the merge commit `vYYYY.M.D` and publish a GitHub release: what changed for an agent, the oxoffice version.
4. In a fresh Claude Code session: `/plugin marketplace add oxoffice-dev/oxoffice-skills`, `/plugin install
   oxoffice@oxoffice-skills`, then one Word task, one PowerPoint task and one Excel task, each on a file the skill has not seen.
