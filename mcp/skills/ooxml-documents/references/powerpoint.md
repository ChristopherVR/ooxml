# PowerPoint

Begin an existing deck with `review_presentation`. Follow nextSlide with startSlide for more. Inspect relevant slides and speaker notes with `get_slide`, check `get_theme_info` and `get_layouts`, and preserve the master and unrelated objects. Use `find_placeholders` and `apply_template` for token replacements. Use `update_table_cells` or `update_chart_series_data` to edit native objects. Re-read ids after duplicating or reordering slides.

## Choose what each slide shows

Pick a `theme` that suits the topic: business, editorial, midnight, forest, vivid or minimal. Write titles that state the conclusion. Avoid several bullet slides in a row. A slide shows one of these:

| Content                      | Field                                                    |
| ---------------------------- | -------------------------------------------------------- |
| A list of points             | `bullets`                                                |
| One to four headline numbers | `figures`: `value`, `label`, optional `detail`           |
| Two options side by side     | `columns`: two of `heading` and `bullets`                |
| Three to six steps or dates  | `steps`: `title`, optional `detail` and `when`           |
| Someone's words              | `quote`: `text`, optional `attribution`                  |
| Data                         | `chart` or `table`, with optional `bullets` as takeaways |

A slide with only a title, and an optional `subtitle` and `byline`, becomes the cover, a section or the closing. Set `layout` to `section` or `closing` when its position does not say which. A closing may list next steps in `bullets`.

Use line for trends, column or bar for comparisons, area for volume, and pie or doughnut for up to six parts of a whole. Set `stacked` when series add up. `format` is number, currency, percent (42 reads 42%) or fraction (0.42 reads 42%), and `scale` shows thousands or millions. Put precise values in a table with equal-length rows and column headings in the first row. Take figures and quotes from the source, never from memory.

Long lists and tables continue on further slides, so slide indexes can differ from the outline. Text that cannot fit is refused with the slide to change.

## Turn a workbook range into a slide

Read the source cells, units and formula results first. Use the [Excel example](excel.md) if a sample is needed. Map only the two monthly records to the chart. Put the change in the title and the range in speaker notes. Name the category to emphasise in `highlight`. Each chart carries an embedded workbook for editing its data. The values are a snapshot with no live link to the source file.

```json
{
	"name": "create_presentation",
	"arguments": {
		"filePath": "pilot.pptx",
		"theme": "business",
		"slides": [
			{ "title": "Pilot orders", "subtitle": "May compared with June" },
			{
				"title": "June brought 17 more orders than May",
				"chart": {
					"type": "column",
					"categories": ["May", "June"],
					"series": [{ "name": "Orders", "values": [26, 43] }],
					"highlight": "June"
				},
				"notes": "Source: orders.xlsx, Orders!A1:B4. The change is June minus May."
			}
		]
	}
}
```

```json
{
	"name": "get_slide",
	"arguments": { "filePath": "pilot.pptx", "slideIndex": 1, "includeChartData": true }
}
```

Compare the returned category order, values and notes with the original records. Check the truncated flag. Run `validate_presentation` for package integrity and `run_accessibility_check` for accessibility findings. Review `review_presentation` warnings for possible overflow or shapes outside the canvas. Inspect the affected `export_slide_svg` previews with a renderer and check export warnings. Deliberate bleed and text auto-fit can trigger estimates. A clean estimate does not establish a visual match.
