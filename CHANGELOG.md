# Changelog

All notable changes to CubeConnector will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.0.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

## [1.2.0] - 2026-12-07

### Added
- **In-Excel configuration wizard** (**Data ▸ CubeConnector ▸ Manage Formulas**), docked as a task pane: sign in, pick a workspace, model and measure, add filters, and save — no JSON editing required.
  - Searchable model, measure and filter-field pickers with grouping and descriptions
  - Independent Match / Range-start / Range-end filter kinds, with data types taken from the chosen field
  - Example value shown for the selected filter field
  - Import and export of formula definitions
  - Follows the Office light/dark theme
- **Live formula registration**: new and changed formulas work immediately; Excel only needs a restart when a formula is removed.
- **Multiple models**: one connection per dataset, with readable connection names.
- **Auto-refresh** toggle on the ribbon (off by default), with a first-run prompt.
- **Optional zero-click sign-in add-on** (`WamHelper`), which uses Windows single sign-on when your environment allows it.

### Changed
- Formulas are now stored per user (in `%LOCALAPPDATA%\CubeConnector`) instead of in `CubeConnectorConfig.json` next to the add-in. On first run, an existing `CubeConnectorConfig.json` beside the `.xll` is imported automatically.
- New formulas no longer get a forced `CC.` prefix; you choose the full name. Existing formula names are kept as they are. Names that clash with built-in Excel functions are blocked.
- Sign-in runs in the background and no longer freezes Excel; it can be cancelled and retried.
- Ribbon redesigned. **Clear Cache** has moved into the **Refresh** drop-down.
- Download is now `CubeConnector.zip` containing `CubeConnector.xll` and `WebView2Loader.dll` (keep them in the same folder).

### Removed
- The standalone web-based Config Editor (GitHub Pages). Use the in-Excel wizard instead.
- **Drill to Pivot** is hidden for now, pending more testing. Drill to Details is unchanged.

### Fixed
- Keyboard focus returns to the worksheet after using the task pane.
- Table names in generated DAX filters are now quoted, so names with spaces work.
- Force refresh no longer loops a pop-up when nothing needs refreshing.
- Refresh no longer briefly shows the hidden cache and query sheets while they are created.
- Changing a formula's number of parameters re-registers it without a restart, and no longer pops up a "Repeated function name" warning.

## [1.1.1] - 2026-01-31

Covers changes released in 1.1.0 and 1.1.1.

### Added
- Dynamic function registration from JSON configuration
- Intelligent caching system with hidden worksheet storage
- Drill-to-details functionality via context menu
- Drill-to-pivot functionality via context menu
- Custom Excel ribbon integration in Data tab
- Support for multiple filter types (List, RangeStart, RangeEnd, Single)
- Support for multiple data types (text, date, numeric)
- DAX query builder with dynamic CALCULATE generation
- Power BI XMLA endpoint connectivity
- Azure AD authentication support
- Cache refresh via ribbon button and context menu
- Query pool analyzer for optimization
- **Support for UDFs in arithmetic expressions** (e.g., `=MyFunc(1)+50`, `=MyFunc(1)*2`)
- **Support for multiple UDFs per cell** (e.g., `=MyFunc(1)+MyFunc(2)`) - each UDF cached separately
- **Force Refresh option** when no cells need refreshing - clears and rebuilds entire cache
- **Protection for drill features** - prevents drillthrough on cells with multiple UDFs
- **Enhanced error detection** - refresh finds cells with #VALUE! in addition to #REFRESH
- **COM Variant type conversion** for proper Excel marshaling and calculation support

### Changed
- UDF functions now use `IsMacroType=false` to enable arithmetic expression support
- Cache manager uses static Excel Application reference instead of per-call access
- Refresh manager detects and parses multiple UDF calls within a single formula
- Error display: standalone UDFs show #REFRESH, UDFs in expressions show #VALUE! (both resolved on refresh)

### Fixed
- **Critical**: UDFs now work correctly in arithmetic expressions without #VALUE! errors
- **Critical**: Multiple UDFs per cell are properly identified and cached during refresh
- Type marshaling issues that prevented calculated results in Excel formulas

## [1.0.0] - 2026-01-17

### Added
- Core functionality for querying Power BI datasets from Excel
- Configuration-based UDF generation
- Cache management system
- Drillthrough capabilities
- Excel ribbon UI

---

## Version History Format

### [Version] - YYYY-MM-DD

#### Added
New features and capabilities

#### Changed
Changes to existing functionality

#### Deprecated
Features that will be removed in future versions

#### Removed
Features that have been removed

#### Fixed
Bug fixes

#### Security
Security-related changes and fixes

---

## Release Notes

### How to Read Version Numbers

Given a version number MAJOR.MINOR.PATCH (e.g., 1.2.3):

- **MAJOR** version changes when incompatible API changes are made
- **MINOR** version changes when functionality is added in a backwards-compatible manner
- **PATCH** version changes when backwards-compatible bug fixes are made

### Upgrade Guide

When upgrading between versions, check the relevant sections above for:
- **Breaking changes** (marked in Changed or Removed sections)
- **New features** (marked in Added section)
- **Deprecation warnings** (marked in Deprecated section)

Always back up your workbooks and configurations before upgrading.

---

[Unreleased]: https://github.com/ejheflin/CubeConnector/compare/v1.2.0...HEAD
[1.2.0]: https://github.com/ejheflin/CubeConnector/compare/v1.1.1...v1.2.0
[1.1.1]: https://github.com/ejheflin/CubeConnector/compare/v1.0.0...v1.1.1
[1.0.0]: https://github.com/ejheflin/CubeConnector/releases/tag/v1.0.0
