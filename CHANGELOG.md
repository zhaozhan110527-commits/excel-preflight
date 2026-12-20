# Changelog

## v0.2.22
- Stale success message removal now deletes the `#checkPassed` DOM element directly; the v0.2.21 regex only matched single-quoted attributes and failed in real browsers, which serialize attributes with double quotes.

## v0.2.21
- Editing rules after a clean check now removes the stale "No issues found" success message, leaving only the single stale-report hint until the next check.

## v0.2.20
- The stale-report hint is now idempotent: repeated rule edits (including per-keystroke input events) show "Changed — run check again" only once.

## v0.2.19
- Manual rule text edits (min/max/allowed values) register their operation order on the `input` event, so a value typed but not yet blurred is no longer overwritten by a slow template import finishing afterwards.
- Per-column operation order is stored in a `Map`, so columns named `__proto__`, `constructor`, `prototype` or `toString` keep correct rule priority.
- Regression tests added for unfocused edits, special column names, and slow-JSON races against saved/industry templates; README now documents the rule-priority semantics.

## v0.2.18
- Rule-template operations are ordered by user initiation, not file-read completion: a slow JSON import finishing after a newer import, saved-template load, industry template or manual edit can no longer overwrite the newer rule for the same column, while columns the newer operation did not cover still merge (partial-merge semantics preserved). Industry replacement acts as a barrier for earlier pending imports.
- Expanded web regression tests: JSON async ordering (unique/max/manual-edit/invalid/file-switch), real Education to CRM switch, strict pending-header matrix across entry points, save/load round-trip, target-template continuous-upload order.

## v0.2.17
- Blank/whitespace candidate header rows and header rows below an XLSX sheet's used-range start are rejected before any state changes; the previous rules, target template, report and exports are preserved.
- Target-template and rule-template uploads re-validate the data/header context after the async file read, so a stale read cannot commit over a changed header, file or sheet.
- Partial template merge prompt now reports the cumulative missing columns, matching the check report.
- Invalid new-file/sheet setup disables all report export buttons.
- Added dependency-free web regression tests (`node tests/web_regressions.mjs`) covering header validation, XLSX offset bounds, async upload races and template merge prompts. (CI workflow still pending push permission.)

## v0.2.16
- Target-template upload respects pending header changes; out-of-range/unsafe header rows rejected before state changes.

## v0.2.15
- Apply-header and run-check use the same strict header parsing; illegal values like 2abc/2.5 are rejected instead of truncated.

## v0.2.14
- Strict header-row parsing: invalid pending header values (0, empty, decimals, text) also block template application.

## v0.2.13
- Template application is rejected while a header-row change is unapplied, so data range can never shift implicitly.

## v0.2.12
- Industry template replacement resets all column controls to defaults before applying, so results no longer depend on template click history.

## v0.2.11
- Built-in industry templates replace previous template constraints instead of merging; imported partial rule JSON still merges per column.

## v0.2.10
- Template rules merge per column across consecutive imports; saved/exported templates include missing-column constraints.

## v0.2.9
- Template import purges stale same-column snapshots across header rows; web rejects unknown rule fields; stale results hidden on invalid header.

## v0.2.8
- CLI rejects top-level null rules and unknown rule fields; empty-first-row files/sheets no longer inherit old state; partial-column templates restore consistently; web rejects null/bool/array ranges.

## v0.2.7
- Only user-initiated template replacement clears manual overrides; internal template restore preserves them. Mobile-Number alias; CLI rejects null ranges.

## v0.2.6
- Importing a new template clears stale manual snapshots; invalid hand-filled ranges cannot be exported/saved; Automobile compound fields no longer misread as mobile; CLI alias type validation; column-order hint; version shown in page.

## v0.2.5
- Fix regressions: target-template upload invalidates old report, manual restore no longer overwrites template constraints, built-in industry templates work again, manual rules cleared per file, hand-filled range validation, extra-column hints restored, CLI Mobile aliases synced.

## v0.2.4
- Manual rule overrides survive header switching; empty target templates rejected; unified target-match counting; web boolean/range validation; Mobile alias narrowing.

## v0.2.3
- Header change recomputes target-template matching; re-applying same header preserves manual rules; web rejects alias conflicts and invalid enums; one-to-one template match counting; Mobile keyword narrowed.

## v0.2.2
- Cross-file header-row reset, unapplied header changes block check, re-applying same header keeps template constraints, web duplicate-rule rejection, normalized target-template duplicate detection, CLI duplicate-header data error, header type/alias validation, Mobile column guess, negative-number preservation in marked CSV, strict date separators.

## v0.2.1
- Structural errors now count in results: missing template/target columns, duplicate target columns; stale results invalidated on any data/rule/template change; physical row numbers for offset sheets; CLI rejects duplicate/conflicting rules, non-finite ranges and invalid enum types; JSON report masking; marked-CSV formula guard; strict date matching.

## v0.2.0
- Fix false-pass (P0) issues: unified required/unique rule fields with legacy aliases,
  missing template columns now reported, numeric range enforced regardless of type,
  physical row/column offsets for offset headers, extra data columns flagged,
  empty files reported, strict date/number validation, CSV formula-injection guard,
  sensitive values masked in web reports.
- Add target import template column matching (missing / extra / duplicate / order).
- Error filter, click-to-locate, stale-report invalidation, mobile layout, accessibility.
- Expanded tests. (CI workflow file prepared locally; pending push permission.)

## v0.1.0
- Initial release: web version, CLI, Agent Skill, industry templates.
