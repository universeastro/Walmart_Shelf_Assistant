# BHF0907 user acceptance fixture

## Source

The source files were supplied in `D:\新建文件夹`. A private, Git-ignored snapshot is stored in
`fixtures/private/user_test_bhf0907`. The source directory is read-only for this workflow.

## Identified roles

- `上架模板.xlsx`, `运费模板.xlsx`, `自定义SKU.xls`: blank templates.
- `9.7上架模板.xlsx`, `9.7运费模板.xlsx`: manually completed results.
- `9.7.1自定义SKU1.xls`, `9.7.2自定义SKU1.xls`, `9.7.3自定义SKU1.xls`: manually completed SKU mappings.
- `沃尔玛价格计算.xls`: a price workbook containing older batch data, not BHF0907 results.

The BHF0907 templates are registered in `config/templates_bhf0907.json`, and merchant constants are
stored in `config/bhf0907.json`. Their copied template directory is `templates/bhf0907`.

## Read-only validation results

- Product result: 1,203 rows and 1,170 unique SKU values.
- Logistics result: 1,203 rows and the same row-by-row SKU sequence as the product result.
- Custom SKU files: 1,527 rows and 1,487 unique platform SKU values.
- Product result contains 33 duplicate SKU rows.
- Nine product rows have no main image URL.
- 384 product SKU values do not occur in the supplied custom SKU mappings.
- The custom SKU mappings contain 40 duplicate rows.
- The supplied price workbook contains zero BHF0907 SKU values.
- Warranty text has 1,194 different return periods ranging from 60 to 1,253 days. Only one row uses
  60 days. These varying policy periods are not accepted as a business rule.
- The manually saved product and logistics files changed protected OOXML parts outside the registered
  writable worksheets. Automated output must continue to be produced from clean template copies.

## Test status

Status: `BLOCKED_MISSING_SOURCE_INPUT`

The folder does not contain the original selection/import workbook that supplied source SKU, parent
SKU, cost, weight, dimensions, content, color, size, and image URLs. It also does not contain an unused
EAN pool for this merchant. The completed result cannot be used as its own input because that would
hide mapping and transformation errors.

To run the full acceptance test, add the original BHF0907 selection/import workbook and the merchant's
unused EAN pool. The expected run uses:

```powershell
.\scripts\run.ps1 prepare `
  --input 'C:\path\BHF0907选品.xlsx' `
  --profile bhf0907 `
  --job-dir jobs\user-test-bhf0907
```

The generated files should be compared by SKU and registered fields. Exact file hashes are not a valid
comparison because manual Excel saves alter unrelated OOXML package parts.
