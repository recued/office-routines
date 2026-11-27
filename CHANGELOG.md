# Changelog

## 0.1.0-rc.18

- Record workbook and named-text edits in the Office preview add-in, then
  replay recipes from the pane, CLI, or an MCP client.
- Use `ofrt` with an installed OfficeCLI. Build reports, fill templates,
  compare amount columns, and transform CSV and XLSX data across files.
- Connect to MCP over stdio or HTTPS. Configure allowed folders for remote
  saved-file jobs. Saved-file MCP replay creates checked copies.
- The Mac companion reserves both localhost addresses. Pairing codes
  expire after ten minutes or one successful enrollment. Connected Office
  apps still reuse their enrollment across restarts.
- Release archives use the same tagged source and include third-party
  license notices. The Mac disk image requires Developer ID signing and
  Apple notarization.
