# Word

Use `docx_find_text` for a narrow search across text runs and stories. Confirm the paragraph and adjacent runs with `docx_inspect`. A match may cross runs with different formatting. Preserve the surrounding characters when replacing a whole run. Check `docx_list_fields` for fields and `docx_list_form_fields` for input controls.

Use `docx_suggest_run_text` for reviewable revisions. For an ordinary direct correction use `docx_set_run_text`. After inserting or deleting paragraphs, inspect again because later paragraph ids can shift. Editing a .dotx template requires a new .docx output path.

For a new report use `docx_create` with structured blocks. Put the finding first, then the evidence and next step. Tables use the first row as a repeating header.

```json
{
	"name": "docx_create",
	"arguments": {
		"filePath": "pilot.docx",
		"blocks": [
			{ "type": "title", "text": "Pilot orders" },
			{ "type": "paragraph", "text": "The pilot handled 17 more orders in June than in May." },
			{ "type": "heading", "level": 1, "text": "Monthly results" },
			{
				"type": "table",
				"rows": [
					["Month", "Orders"],
					["May", "26"],
					["June", "43"]
				]
			},
			{ "type": "paragraph", "text": "Source: orders.xlsx, Orders!A1:B3." }
		]
	}
}
```

Reopen with `docx_inspect`. Check the heading levels, cells, list numbering and revision marks. If a page preview is needed and a new output is authorised, use `docx_export_pdf` with a fresh PDF path. Check its font substitutions and approximation report.
