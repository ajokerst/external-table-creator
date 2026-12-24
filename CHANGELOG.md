# Changelog

## 1.0.1 - 2026-12-24

- Added offline tests.

## 1.0.0 - 2026-12-23 - First public version

### Fixed
- "Skip" now changes nothing. Before, a skipped or refused table could still create or alter a wrapper view in the source database.
- An external table whose definition cannot be rebuilt (a data source that is not RDBMS) is no longer dropped.
- The restored definition keeps column collations.
- Column-level GRANT, DENY and REVOKE are re-applied after a recreate, not only object-level ones.
- If a failed CREATE also broke the connection, it is reopened before the restore.
- A table name containing `*/` or `/*` no longer breaks the wrapper view statement.
- Tables whose names differ only by case are ticked separately.

### Changed
- Optional `-TenantId` parameter; the default is your own default tenant.
