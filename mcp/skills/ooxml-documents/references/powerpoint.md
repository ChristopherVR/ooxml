# PowerPoint

Begin an existing deck with `review_presentation`. Follow nextSlide with startSlide for more. Inspect relevant slides and speaker notes with `get_slide`, check `get_theme_info` and `get_layouts`, and preserve the master and unrelated objects. Use `find_placeholders` and `apply_template` for token replacements. Use `update_table_cells` or `update_chart_series_data` to edit native objects. Re-read ids after duplicating or reordering slides.

## Turn a workbook range into a slide

Read the source cells, units and formula results first. Use the [Excel example](excel.md) if a sample is needed. Map only the two monthly records to the chart. Put the change in the title and the range in speaker notes. Each chart carries an embedded workbook for editing its data. The values are a snapshot with no live link to the source file.

```json
{
	"name": "create_presentation",
	"arguments": {
		"filePath": "pilot.pptx",
		"slides": [
			{ "title": "Pilot orders" },
			{
				"title": "June brought 17 more orders than May",
				"chart": {
					"type": "column",
					"categories": ["May", "June"],
					"series": [{ "name": "Orders", "values": [26, 43] }]
				},
				"notes": "Source: orders.xlsx, Orders!A1:B4. The change is June minus May."
			}
		]
	}
}
```

Use one chart or table per slide. Use line for trends, bar for long category labels and column for short comparisons. An optional bullets list appears beside the visual, so keep it short. Put precise values in a table with equal-length rows and column headings in the first row.

```json
{
	"name": "get_slide",
	"arguments": { "filePath": "pilot.pptx", "slideIndex": 1, "includeChartData": true }
}
```

Compare the returned category order, values and notes with the original records. Check the truncated flag. Run `validate_presentation` for package integrity and `run_accessibility_check` for accessibility findings. Review `review_presentation` warnings for possible overflow or shapes outside the canvas. Inspect the affected `export_slide_svg` previews with a renderer and check export warnings. Deliberate bleed and text auto-fit can trigger estimates. A clean estimate does not establish a visual match.
