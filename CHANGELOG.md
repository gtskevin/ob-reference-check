# Changelog

## 2.0.0 — 2026-12-27

- Match author sequences and year suffixes conservatively. Extract multiple narrative years, possessives, common Chinese author–year citations, Word tables, footnotes and endnotes.
- Check supplied DOIs directly. Mark unresolved identities and incomplete page ranges for review. Add publication notices, article numbers, overlapping pages and optional APA screening.
- Prioritize definitions, scales, methods, causal language, mechanisms, levels of analysis and quotations for source review. Show evidence and suggested rewrites alongside each use.
- Compare revisions with `--previous` and check a response letter separately with `--response-letter`. Keep correspondence, evidence and review coverage bound to their source files.
- Keep DOI batch checks offline with `--offline`. Reject unresolved citation matches and incomplete full-text evidence when finalizing support claims.

### Migration from 1.x

Update the whole skill directory, retain local customizations and rescreen the manuscript in a fresh output directory. New retrievals use a different cache namespace. Use `--prepare-final` to create a new template. Specify the bibliography check explicitly and include the ninth dimension, `integrity`. Recheck each citation in context before transferring judgments.

### Validation

146 automated tests passed locally, including Markdown, DOCX and PDF fixture checks. These tests exercise known behaviors and do not estimate accuracy on arbitrary manuscripts.

## 1.4.0 — 2026-10-08

- Check the public GitHub version manifest when invoked, cache results, and offer updates without installing them. Offline/network failures leave the academic workflow usable.
- Record review coverage explicitly; unreviewed dimensions cannot appear completed.
- Recompare cached bibliography records, bind historical verdicts to entry fingerprints, and review each citation use independently.
- Preserve year suffixes and citation ambiguity; compare volume/issue values and flag title/author differences.
- Bind final verdicts to manuscript bytes and current screening content. Add `--prepare-final` and relocated-source support.
- Correct appendix wording so partially reviewed entries are not presented as completely verified.

### Migration

Rescreen legacy data without `paper.sha256`. Generate a new empty template with `--prepare-final`, then verify and migrate applicable verdicts; old verdict files without `binding` cannot finalize. Old installations require one manual upgrade to gain update checks.

### Validation

Tests cover review integrity, citation matching, cache behavior, version mismatches, and update failures. Markdown/DOCX/PDF fixture replay is offline with synthetic lookup responses, not a live scholarly validation or a measured accuracy benchmark.
