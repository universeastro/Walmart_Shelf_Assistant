# Implementation status

## Implemented

- Reads real `.xls`, `.xlsx`, and XLSX files carrying a `.xls` extension by file signature.
- Generates batch-prefixed custom SKU and parent SKU values.
- Identifies parent placeholder records from child references.
- Blocks missing content, price, weight, cost, image, duplicate SKU, and exhausted EAN cases.
- Blocks fewer than three image URLs, invalid required image URLs, non-English content, and duplicate child colors within a parent group.
- Registers exact template hashes, expected header cells, data start rows, and writable columns.
- Binds merchant settings, template coordinates, and template directories into validated user profiles.
- Locks each profile-based job and its scan evidence to the same user across all workflow stages.
- Writes only the registered worksheet XML in a copied template.
- Verifies every non-writable OOXML part is byte-content identical to the source template.
- Reopens each output and compares every planned field with its saved value.
- Uses a SQLite EAN registry for idempotent allocation.
- Copies the EAN pool for each build, records allocated custom SKUs beside EANs, and marks used EAN cells without modifying the source pool.
- Rejects invalid EAN-13 values, duplicate EANs, conflicting SKU assignments, and incomplete ERP evidence before build.
- Implements the sensitive-scan state machine and blocks output above risk level C.
- Persists hash-linked content and scan snapshots for each scan round.
- Supports field-limited OpenAI rewrites and rounds 1-3, with manual review after a failed round 3.
- Refuses ERP uploads that are not the manifest-linked `违规词排查.xlsx` file.
- Generates the seven-column ERP scan workbook found in the real sample.
- Includes an optional Playwright ERP upload adapter with persistent login profile support.
- Includes an Excel COM script to fill and recalculate a copied price workbook.
- Includes a full 9.7 golden regression test using private, Git-ignored fixtures.
- Defaults formal output names to the local `MM.DD` date prefix, with explicit prefix and run-date overrides.
- Preserves non-writable columns inside registered worksheets and refuses to overwrite existing outputs.

## Environment-dependent verification

- ERP selectors must be verified after a user logs in. The SSO page currently requires a CAPTCHA.
- Excel COM recalculation must run from a normal interactive Windows desktop session. The Codex
  background process returns Windows error `0x80070520` because it has no interactive login session.
- AI content generation requires `OPENAI_API_KEY`; it is never used for identifiers, prices, dimensions,
  inventory, EAN, or shipping configuration.

## Golden sample findings

- Input rows: 372
- Parent placeholders: 61
- Final product rows: 306
- Final logistics rows: 306
- Custom SKU rows: 372
- Generated logistics fields match the human result exactly.
- Generated custom SKU fields match the human result exactly.
- Generated product fields match the human result except five image cells in the first product.
  Those five human-result URLs were created by changing a source filename suffix and do not exist in
  the source rows. The implementation retains the actual source URLs.
- The human sensitive-scan workbook has one cell where a product title appears in the description
  column. The implementation uses the description from the final product template.
- The historical 9.7 golden source contains six non-parent rows with duplicate variant colors. The
  production default blocks them; the legacy golden test explicitly disables that new rule to keep
  the historical field-level comparison stable.
