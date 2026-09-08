# Third-party base

The Excel MCP base is pinned as source under `third_party/excel-mcp-server-upstream`.

- Upstream: https://github.com/haris-musa/excel-mcp-server
- Commit: `f51340ecd5778952405044b203d3a2d4c8a46833`
- License: MIT

Business workflow code lives under `src/walmart_xlsx_automation` and does not modify the
upstream package. This keeps upstream updates reviewable and prevents business rules from
becoming arbitrary MCP cell operations.

