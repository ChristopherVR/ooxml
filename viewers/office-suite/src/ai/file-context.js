/** Fitted, structured views of attachments. Keep original IDs and indexes for the review card. */
import { runHolds } from './word-edits.js';

function size(value) {
	return JSON.stringify(value).length;
}

function fit(list, budget) {
	let count = 0;
	for (const item of list) {
		budget -= size(item) + 1;
		if (budget < 0) break;
		count++;
	}
	return count;
}

// Leave room for the omission note only when needed. The caller budgets at least 1,000
// characters per document. Always remove whole objects, never pieces of runs or formulas.
function bounded(view, key, unit, budget) {
	const list = view[key];
	if (!list) return view;
	const remaining = budget - size({ ...view, [key]: [] });
	if (fit(list, remaining) === list.length) return view;
	const count = fit(list, remaining - 100);
	return {
		...view,
		[key]: list.slice(0, count),
		omitted: [view.omitted, `${unit} left out to fit: ${list.length - count}.`]
			.filter(Boolean)
			.join(' '),
	};
}

function wordView({ blocks }) {
	const paragraph = (p, cell) => ({
		id: p.id,
		...(p.style && { style: p.style }),
		...(p.numbering && { listLevel: p.numbering.level }),
		...(cell && { cell }),
		runs: p.runs.map((r, runIndex) => {
			const holds = runHolds(r);
			return { runIndex, text: r.text, ...(holds && { holds }) };
		}),
	});
	return {
		paragraphs: blocks.flatMap((b) =>
			b.type === 'paragraph'
				? [paragraph(b)]
				: b.rows.flatMap((row, r) =>
						row.flatMap((cell, c) =>
							cell.paragraphs.map((p) => paragraph(p, { tableId: b.id, row: r, column: c })),
						),
					),
		),
	};
}

function excelView(book, budget) {
	const sheets = [];
	const notes = [];
	const hidden = book.hidden;
	if (hidden?.sheets)
		notes.push(`${hidden.sheets} hidden sheet${hidden.sheets === 1 ? ' was' : 's were'} left out.`);
	if (hidden?.cells)
		notes.push(
			`${hidden.cells} filled cell${hidden.cells === 1 ? '' : 's'} in hidden rows or columns ${hidden.cells === 1 ? 'was' : 'were'} left out.`,
		);
	// The count cap on the engine protects the read. Measure the actual JSON as well:
	// even one quoted cell can be larger than the entire request.
	let left = budget - 180 - size(notes);
	let omitted = 0;
	for (const { index, name, cells, total } of book.sheets) {
		const sheet = { index, name, cells: [] };
		const overhead = size(sheet) + 1;
		if (left < overhead) {
			omitted += total;
			continue;
		}
		left -= overhead;
		for (const cell of cells) {
			const cost = size(cell) + 1;
			if (cost > left) continue;
			left -= cost;
			sheet.cells.push(cell);
		}
		omitted += total - sheet.cells.length;
		sheets.push(sheet);
	}
	if (omitted) notes.push(`Filled cells left out to fit: ${omitted}.`);
	if (sheets.length < book.sheets.length)
		notes.push(`Sheet names left out to fit: ${book.sheets.length - sheets.length}.`);
	return {
		sheets,
		// Hidden sheets count, so the index a new sheet gets is known without naming them.
		sheetCount: book.sheets.length + (hidden?.sheets ?? 0),
		...(notes.length ? { omitted: notes.join(' ') } : {}),
	};
}

export async function inspect(doc, budget = 150000, { includeHidden = false } = {}) {
	const { inspectDocx, readXlsxFilledCells, inspectVisio } = await import('ooxml-core/automation');
	if (doc.kind === 'docx')
		return bounded(wordView(await inspectDocx(doc.bytes)), 'paragraphs', 'Paragraphs', budget);
	if (doc.kind === 'xlsx')
		return excelView(
			await readXlsxFilledCells(doc.bytes, {
				maxCells: Math.floor(budget / 30),
				hidden: includeHidden ? 'include' : 'omit',
				includeDisplayText: true,
			}),
			budget,
		);
	if (doc.kind === 'vsdx') return bounded(await inspectVisio(doc.bytes), 'pages', 'Pages', budget);
	const { inspectPresentationText } = await import('../ai-engines.js');
	return bounded(await inspectPresentationText(doc.bytes), 'slides', 'Slides', budget);
}
