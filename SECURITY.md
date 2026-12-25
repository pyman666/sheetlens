# Security Policy

## Reporting a vulnerability

Please do not open a public issue for security vulnerabilities. Use GitHub's private vulnerability reporting on `https://github.com/pyman666/sheetlens/security/advisories/new` with a minimal reproduction.

## Trust boundaries

- Workbook files and cell values are untrusted input. `sheetlens` reads `.xlsx` files via `openpyxl`/`pandas` without executing macros or external formulas.
- `sheetlens` does not enforce upload byte-size or ZIP-expansion limits itself; callers accepting untrusted uploads should enforce file-size limits at the upload boundary and may pass `max_rows` / `max_cols` to `PyXL` to bound worksheet dimensions.
- `sheetlens` makes no network requests and reads no credentials, environment variables, or provider configuration files.
- When `sheetlens.llm` is used with a caller-supplied `ChatClient`, cell contents are treated as untrusted data and proposed specs or overrides are validated deterministically by Python before being returned.
