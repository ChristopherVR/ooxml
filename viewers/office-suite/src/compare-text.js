import { powerpoint, previewShapes, visibleCells, wordParagraphs } from './content-readers.js';

const maxLocations = 20_000;

// Compare content at corresponding locations, never raw XML or hidden workbook cells.
// A moved paragraph can change several locations. This is a preview, not revision history.
async function extract(kind, bytes) {
	const lines = new Map();
	let remaining = 500_000;
	let partial = false;
	function add(location, value) {
		const text = value?.replace(/\s+/gu, ' ').trim();
		if (!text) return false;
		remaining -= text.length + location.length;
		if (remaining < 0 || lines.size >= maxLocations) {
			partial = true;
			return true;
		}
		const previous = lines.get(location);
		lines.set(location, previous ? previous + ' · ' + text : text);
		return false;
	}
	if (kind === 'xlsx') {
		const book = await visibleCells(bytes);
		partial = book.truncated;
		sheets: for (const sheet of book.sheets) {
			for (const cell of sheet.cells) {
				const value = book.text(cell.value);
				const text = cell.formula ? [value, '=' + cell.formula].filter(Boolean).join(' · ') : value;
				if (add(sheet.name + '!' + cell.address, text)) break sheets;
			}
		}
	} else if (kind === 'docx') await wordParagraphs(bytes, add);
	else if (kind === 'pptx') {
		// Only project comparison reads the chart editor's grid. The grid omits
		// filtered series and distinguishes a blank point from a zero.
		const { chartDataToSheet } = await import('ooxml-core/pptx');
		function chart(location, data) {
			const count = data?.series.length;
			// The data sheet pads each series to the longest one. Check the dense
			// size before allocating, including charts with only a few nonempty cells.
			const rows = Math.floor((maxLocations - lines.size) / count);
			if (
				!count ||
				rows < 1 ||
				data.categories.length > rows ||
				data.series.some((s) => s.values.length > rows)
			) {
				partial = true;
				return false;
			}
			const grid = chartDataToSheet(data);
			if (
				!grid.categories.length ||
				data.categoryLevels?.length > 1 ||
				data.series.some((s) => s.xValues || s.bubbleSizes)
			)
				partial = true;
			for (const [row, category] of grid.categories.entries()) {
				for (const [col, series] of grid.series.entries()) {
					const where = location + ' · Row ' + (row + 1) + ' · Series ' + (col + 1);
					const value = series.values[row] ?? 'Blank';
					if (add(where, [category, series.name, String(value)].filter(Boolean).join(' · ')))
						return true;
				}
			}
			return false;
		}
		partial = (await powerpoint(bytes, add, { chart })).partial || partial;
	} else if (kind === 'vsdx')
		await previewShapes(bytes, (page, text, target) =>
			add(page + ' · Shape ' + target.shapeId, text),
		);
	else throw new Error('Unsupported file type.');
	return { lines, partial };
}

// Keep the first differing word in view even in a long paragraph.
function excerpt(value, index) {
	if (!value || value.length <= 180) return value;
	const start = Math.max(0, Math.min(index - 55, value.length - 180));
	const line = value.slice(start, start + 180).replace(/^[\uDC00-\uDFFF]|[\uD800-\uDBFF]$/gu, '');
	return (start ? '…' : '') + line + (start + 180 < value.length ? '…' : '');
}

/** Sequential reads let the first parser release its document before opening the next. */
export async function compareText(kind, saved, incoming) {
	const left = await extract(kind, saved);
	const right = await extract(kind, incoming);
	const items = [];
	let partial = left.partial || right.partial;
	for (const location of new Set([...left.lines.keys(), ...right.lines.keys()])) {
		const before = left.lines.get(location);
		const after = right.lines.get(location);
		if (before === after || (!before && left.partial) || (!after && right.partial)) continue;
		if (items.length >= 24) {
			partial = true;
			break;
		}
		let pos = 0;
		if (before && after) while (pos < before.length && before[pos] === after[pos]) pos++;
		items.push({
			location: excerpt(location, 0),
			before: excerpt(before, pos),
			after: excerpt(after, pos),
		});
	}
	return { items, partial };
}
