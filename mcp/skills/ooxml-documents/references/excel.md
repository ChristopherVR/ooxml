# Excel

Start with `xlsx_inspect`. Use the zero-based sheet index and an A1 range. For a sparse sheet, `xlsx_read_filled_cells` counts omissions. For a named table, use `xlsx_read_table`. Check values, formulas and displayed formats before reusing data. Blank cells and zeroes can have different meanings.

For a new workbook use `xlsx_create` with data. Write identifiers such as `001237` as strings, use numbers for quantities, leave blanks as null and use local formulas for calculated rows. Put the sheet readers should see first at the start of the list.

```json
{
	"name": "xlsx_create",
	"arguments": {
		"filePath": "orders.xlsx",
		"data": [
			{
				"name": "Orders",
				"rows": [
					["Month", "Orders"],
					["May", 26],
					["June", 43],
					["Change", "=B3-B2"]
				]
			}
		]
	}
}
```

```json
{
	"name": "xlsx_read_range",
	"arguments": { "filePath": "orders.xlsx", "sheetIndex": 0, "range": "A1:B4" }
}
```

Check that B4 calculates to 17. Use rows 2 and 3 for a monthly chart. The change is a derived metric, so keep it out of the category series.

For an existing workbook, preview edits with `xlsx_propose_edits`. Review dependent values, omissions and warnings. Give the exact proposal to `xlsx_apply_proposal` after approval. A changed file needs a new proposal. Recheck affected ranges and totals. External references and formulas that call services are restricted.
