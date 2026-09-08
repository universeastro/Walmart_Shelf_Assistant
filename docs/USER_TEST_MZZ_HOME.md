# MZZ home user acceptance test

## Source and template selection

The supplied source is `D:\用户测试2`. It remains read-only. A private, Git-ignored snapshot is stored
in `fixtures/private/user_test_mzz_home`.

`家居上架魔板` contains two product workbooks. `上架表.xlsx` is a legacy 94-column template.
`上架表魔板.xlsx` is the 103-column template used by all three manual result batches, so it is the
registered product template. Its three example rows are removed whenever the workflow writes a copy.

The registered copies and configuration are:

- `templates/mzz/商品上架模板.xlsx`
- `templates/mzz/物流模板.xlsx`
- `templates/mzz/自定义.xls`
- `config/templates_mzz_home.json`
- `config/mzz_home.json`

The merchant constants confirmed across the completed results are brand `Koapqtx`, fulfillment center
`10003132641`, inventory `1000`, condition `New`, fulfillment lag time `5`, and shipping template
`202603999003025029` for the two complete logistics batches.

## Batch results

| Batch | Custom SKU rows | Product rows | Logistics rows | Result |
| --- | ---: | ---: | ---: | --- |
| 8.20 | 308 | 260 | 260 | Product and logistics SKU sequences match |
| 8.28 | 366 | 313 | 313 | Product and logistics SKU sequences match |
| 9.4 | 241 | 194 | 1 example row | Logistics result is missing |

For 8.20 and 8.28, the 48 and 53 custom SKU values not written to the product result are exactly the
variant parent placeholders. For 9.4, 41 are parent placeholders and these six additional custom SKU
values do not occur in the product result:

```text
MZZ0904DCC260810005
MZZ0904DCC260810005A
MZZ0904DCC260810005B
MZZ0904DCC260810005C
MZZ0904DCC260810005D
MZZ0904DCC260810005E
```

Across all three batches:

- 767 product rows have unique SKU values.
- 767 EAN values are unique, 13 digits, and have valid EAN-13 check digits.
- Required title, price, EAN, description, five bullets, and main image fields are populated.
- Prices are positive and no formula error values were detected.
- Brand, fulfillment center, inventory, condition, lag time, and 60-day warranty text are consistent.

Manual Excel saves changed protected OOXML package parts for the completed 8.20 and 8.28 workbooks.
They remain useful field-level golden results, but automated output must always start from registered
clean template copies and compare only registered writable fields.

## Current test status

- Template registration and shifted-column write test: `PASS`.
- 8.20 structural golden test: `PASS`.
- 8.28 structural golden test: `PASS`.
- 9.4 product/custom structural test: `PASS_WITH_EXCLUSIONS`.
- 9.4 logistics test: `FAIL_MISSING_RESULT`.
- Full source-to-output acceptance test: `BLOCKED_MISSING_SOURCE_INPUTS`.

The supplied folders do not contain the original selection/import workbook, price-calculation result,
unused EAN pool, or ERP sensitive-word scan evidence. A completed Walmart result must not be used as
its own source because that would conceal transformation errors.

When those inputs are available, run each batch with the same merchant profile and a batch-specific
prefix. For example:

```powershell
.\scripts\run.ps1 prepare `
  --input 'C:\path\8.28选品.xlsx' `
  --profile mzz_home `
  --batch-prefix MZZ0828 `
  --job-dir jobs\user-test-mzz-0828
```

Use `MZZ0820`, `MZZ0828`, or `MZZ0904` for the matching batch. After price recalculation and ERP
approval, compare generated product, logistics, and custom SKU values against the corresponding manual
result by SKU and registered field.
