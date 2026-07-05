# Changelog

All notable changes to this project will be documented in this file.

## [0.1.0] - 2026-07-05

### Added

- Initial VS Code extension bootstrap with TypeScript strict mode.
- Command registration:
  - `excelLambda.extract`
  - `excelLambda.sync`
  - `excelLambda.syncAll`
- Explorer context menu integration for `.xls`, `.xlsx`, `.xlsm`, and `.lambda`.
- Workbook defined-name reader/writer based on SheetJS.
- LAMBDA extraction flow to workbook-scoped folders: `lambdas/<workbook_name>__<ext>/`.
- Metadata export in `.lambda` files:
  - Name
  - Scope (`Workbook` or `Worksheet:<SheetName>`)
  - Description
  - Source workbook tracking
  - Canonical formula
  - Localized preview formula
  - Raw formula snapshot
- Sync individual (`.lambda`) and Sync ALL (`workbook`) flows with workbook backup creation.
- Backup retention policy: keep only the 5 most recent backups per workbook.
- Scope safety checks: invalid worksheet scope blocks single sync and is skipped in sync-all.
- Dependency analyzer baseline service.
- Extensible parser service for formula interpretation and metadata parsing.
- Localization mapping system:
  - starter locale maps (`pt-BR`, `en-US`, `es-ES`, `fr-FR`, `de-DE`)
  - user custom map merge via extension settings
- Vitest setup with unit tests for parser, workbook services, and localization behavior.
- ESLint, Prettier, esbuild, and packaging scripts.
