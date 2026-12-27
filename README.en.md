<div align="center">

<img src="assets/banner.svg" alt="ob-reference-check — a full reference-list health check before you submit" width="800">

English · **[中文](README.md)**

[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg?style=for-the-badge)](LICENSE)
[![Python 3.9+](https://img.shields.io/badge/Python-3.9%2B-blue.svg?style=for-the-badge)](ob-reference-check/scripts/requirements.txt)
[![Formats](https://img.shields.io/badge/Supports-.docx%20%2F%20.pdf%20%2F%20.md-orange.svg?style=for-the-badge)](#-quick-start)

</div>

# ob-reference-check 2.0.0

Check author–year references before submission or during revision. The script screens the manuscript. The reviewer checks the evidence for each claim and records proposed edits, unresolved items and gaps in coverage.

[Changes in 2.0](CHANGELOG.md) · [Review workflow and JSON fields](ob-reference-check/SKILL.md) · [Sample manuscript](tests/fixtures/test_paper.md)

<a id="checks"></a>

## Nine review dimensions

| Check | What to look for |
| --- | --- |
| Existence | Confirm candidate works and investigate unmatched entries using the publisher’s record. |
| Metadata | Compare author order, title, year, journal, volume, issue, pages, article number and DOI. A record with only the first page leaves the end page unverified. |
| Correspondence | Check missing, unused and ambiguous references, including coauthors and a/b suffixes. |
| Duplicates | Inspect repeated titles and DOIs. |
| Timeline and preprints | Check scheduled issues, online-first dates and published versions. |
| Internal consistency | Review overlapping page ranges, swapped DOIs, ordering and stray numbering. |
| Claim support | Check each use against the source, especially constructs, scales, methods, direction, causality and level of analysis. |
| Formatting | Check internal consistency. Use `--apa` for additional style hints. |
| Publication status | Investigate retractions, corrections and expressions of concern. Read the notice to determine which findings it affects. |

The [earlier report example](assets/report-demo.png) illustrates the layout. In 2.0, expand the citation evidence section to see reviewed sources and locations. Report labels are in Chinese.

## 🚀 Quick Start

**Option 1: Tell your AI assistant (easiest)**

Copy-paste this to your AI assistant (works with Claude Code, Codex, Gemini CLI, and others):

```
Please install this skill for me: https://github.com/gtskevin/ob-reference-check
Then tell me what it can do.
```

**Option 2: GitHub CLI**

```bash
# Claude Code
gh skill install gtskevin/ob-reference-check ob-reference-check --agent claude-code --scope user

# Codex
gh skill install gtskevin/ob-reference-check ob-reference-check --agent codex --scope user
```

**Option 3: Manual install**

```bash
git clone https://github.com/gtskevin/ob-reference-check.git
# Claude Code
cp -r ob-reference-check/ob-reference-check ~/.claude/skills/
# Codex
cp -r ob-reference-check/ob-reference-check ~/.codex/skills/
```

<a id="manual-run"></a>

## Run the checker locally

Use Python 3.9+ in the cloned repository. The first command runs a sample without network requests. The second compares a revision with a previous screening and a response letter. Replace the example paths with your files.

```bash
python3 -m venv .venv
.venv/bin/python -m pip install -r ob-reference-check/scripts/requirements.txt
.venv/bin/python ob-reference-check/scripts/refcheck.py tests/fixtures/test_paper.md --offline --outdir review/demo
.venv/bin/python ob-reference-check/scripts/refcheck.py revised.docx --previous previous.json --response-letter reply.docx --apa --outdir review/round2
```

Use a fresh output directory for each run. The JSON and HTML files are screening drafts. The reviewer should check added or changed citations first. A citation used only in a response letter may be intentional. The comparison never carries forward a support judgment automatically.

## Coverage and privacy

- Accepts DOCX, text PDFs, Markdown and plain text. Check author boundaries, PDF line breaks, text boxes, tracked changes and inherited formatting manually. Scanned PDFs need OCR.
- Online lookups can send titles, DOI identifiers or individual bibliography strings to Crossref, OpenAlex and, if configured, Semantic Scholar. Service limits and coverage vary. Use `--offline` for local cache access only. Treat local reports as manuscript material.
- No match leaves a work unresolved. An empty notice list cannot rule out a correction. Review methods, measures and quotations in the original text whenever the abstract is insufficient.

## Upgrade from 1.x

Update the entire skill after preserving local changes. Rescreen in a new directory and generate a fresh review template with `--prepare-final`. The [workflow](ob-reference-check/SKILL.md) explains evidence fields and version binding. To check the upstream version immediately, run `python3 ob-reference-check/scripts/check_update.py --force`.

[MIT license](LICENSE)
