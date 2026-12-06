# Privacy

oxoffice-skills is a Claude plugin: three skills and their references, documentation and examples only. It has no
server, no account and no telemetry.

## What the plugin collects

Nothing. It reads the Word, PowerPoint and Excel files you point it at, on your machine, and writes the files you ask
for there too. It keeps no copy of your documents and records nothing about you or your use of it.

## What leaves your machine

- **Nothing from your documents.** oxoffice runs locally and makes no network request.
- **One download, only if you say yes.** The skills use the oxoffice (0.17.0 or later) already on your machine.
  When it is missing, Claude asks you first, and only after your yes fetches exactly oxoffice 0.17.0 from the
  channel you accept (PyPI through `uv` or `pip`, the prefix.dev conda channel through `pixi` or `conda`; uv may also
  fetch a Python 3.10 or later). Without your yes, nothing is downloaded and Claude tells you how to install it.
  That request carries none of your data, and the service's own privacy statement applies to it.
- **Your conversation with Claude.** When Claude reads a document through these skills, the text it reads becomes
  part of your conversation, which the Claude product you use handles under its own terms and privacy policy.
  The plugin adds no other destination.
