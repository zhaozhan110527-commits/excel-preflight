# Changelog

## v0.2.0
- Fix false-pass (P0) issues: unified required/unique rule fields with legacy aliases,
  missing template columns now reported, numeric range enforced regardless of type,
  physical row/column offsets for offset headers, extra data columns flagged,
  empty files reported, strict date/number validation, CSV formula-injection guard,
  sensitive values masked in web reports.
- Add target import template column matching (missing / extra / duplicate / order).
- Error filter, click-to-locate, stale-report invalidation, mobile layout, accessibility.
- CI workflow and expanded tests.

## v0.1.0
- Initial release: web version, CLI, Agent Skill, industry templates.
