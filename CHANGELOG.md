# Changelog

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
