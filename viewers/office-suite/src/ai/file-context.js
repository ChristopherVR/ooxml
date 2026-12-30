/**
 * Structured views of attachments. Keep original IDs and indexes for the review card. A file is
 * read once (`readContent`) and cut to its share of the request afterwards (`fitContent`), from
 * the start or, with `rank`, by how much each part matters to the question.
 */
import { runHolds } from './word-edits.js';

// More cells than any request holds, so a large workbook is still searched for what matters.
const MAX_CELLS = 40_000;
const LISTS = {
	docx: ['paragraphs', 'Paragraphs'],
	pptx: ['slides', 'Slides'],
	vsdx: ['pages', 'Pages'],
};

export function size(value) {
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

/** The most important whole items that fit, back in their own order. */
function keepBest(list, scores, budget) {
	const kept = new Set();
	const order = list.map((_, i) => i).sort((a, b) => scores[b] - scores[a] || a - b);
	for (const i of order) {
		const cost = size(list[i]) + 1;
		if (cost > budget) continue;
		budget -= cost;
		kept.add(i);
	}
	return list.filter((_, i) => kept.has(i));
}

const BEST = 'The parts that share words with the request were kept.';

// Leave room for the omission note only when needed. The caller budgets at least 1,000
// characters per document. Always remove whole objects, never pieces of runs or formulas.
function bounded(view, [key, unit], budget, rank) {
	const list = view[key];
	if (!list) return view;
	const remaining = budget - size({ ...view, [key]: [] });
	if (fit(list, remaining) === list.length) return view;
	const kept = rank
		? keepBest(list, rank(list), remaining - 160)
		: list.slice(0, fit(list, remaining - 100));
	return {
		...view,
		[key]: kept,
		omitted: [
			view.omitted,
			`${unit} left out to fit: ${list.length - kept.length}.`,
			rank && kept.length && BEST,
		]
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

function hiddenNotes(hidden) {
	const notes = [];
	if (hidden?.sheets)
		notes.push(`${hidden.sheets} hidden sheet${hidden.sheets === 1 ? ' was' : 's were'} left out.`);
	if (hidden?.cells)
		notes.push(
			`${hidden.cells} filled cell${hidden.cells === 1 ? '' : 's'} in hidden rows or columns ${hidden.cells === 1 ? 'was' : 'were'} left out.`,
		);
	return notes;
}

/** Everything read from a workbook. `unread` counts the filled cells past the reader's own cap. */
function excelContent(book) {
	const notes = hiddenNotes(book.hidden);
	const unread = book.sheets.reduce((n, s) => n + s.omitted, 0);
	const view = {
		sheets: book.sheets.map(({ index, name, cells }) => ({ index, name, cells })),
		// Hidden sheets count, so the index a new sheet gets is known without naming them.
		sheetCount: book.sheets.length + (book.hidden?.sheets ?? 0),
		...(notes.length ? { omitted: notes.join(' ') } : {}),
	};
	return { view, unread };
}

function fitWorkbook({ view, unread }, budget, rank) {
	if (!unread && size(view) <= budget) return view;
	// The count cap on the engine protects the read. Measure the actual JSON as well:
	// even one quoted cell can be larger than the entire request.
	let left = budget - 240 - size(view.omitted ?? '');
	let omitted = unread;
	const sheets = [];
	const queue = [];
	for (const { index, name, cells } of view.sheets) {
		const sheet = { index, name, cells: [] };
		const overhead = size(sheet) + 1;
		if (left < overhead) {
			omitted += cells.length;
			continue;
		}
		left -= overhead;
		sheets.push(sheet);
		const scores = rank?.(cells, index);
		cells.forEach((cell, i) => queue.push({ sheet, cell, i, score: scores?.[i] ?? 0 }));
	}
	if (rank) queue.sort((a, b) => b.score - a.score);
	const kept = queue.filter(({ cell }) => {
		const cost = size(cell) + 1;
		if (cost > left) return false;
		left -= cost;
		return true;
	});
	omitted += queue.length - kept.length;
	for (const { sheet, cell } of kept.sort((a, b) => a.i - b.i)) sheet.cells.push(cell);
	const notes = [view.omitted];
	if (omitted) notes.push(`Filled cells left out to fit: ${omitted}.`);
	if (omitted && rank && kept.length) notes.push(BEST);
	if (sheets.length < view.sheets.length)
		notes.push(`Sheet names left out to fit: ${view.sheets.length - sheets.length}.`);
	return { ...view, sheets, omitted: notes.filter(Boolean).join(' ') };
}

/** Everything a request may read of a file: `{ view, unread }`. */
export async function readContent(doc, { includeHidden = false } = {}) {
	const { inspectDocx, readXlsxFilledCells, inspectVisio } = await import('ooxml-core/automation');
	if (doc.kind === 'docx') return { view: wordView(await inspectDocx(doc.bytes)) };
	if (doc.kind === 'xlsx')
		return excelContent(
			await readXlsxFilledCells(doc.bytes, {
				maxCells: MAX_CELLS,
				hidden: includeHidden ? 'include' : 'omit',
				includeDisplayText: true,
			}),
		);
	if (doc.kind === 'vsdx') return { view: await inspectVisio(doc.bytes) };
	const { inspectPresentationText } = await import('../ai-engines.js');
	return { view: await inspectPresentationText(doc.bytes) };
}

/** Cuts what was read to `budget` characters. `rank` scores a list of parts (a sheet's cells). */
export function fitContent(kind, content, budget, rank) {
	return kind === 'xlsx'
		? fitWorkbook(content, budget, rank)
		: bounded(content.view, LISTS[kind], budget, rank);
}

export async function inspect(doc, budget = 150000, options = {}) {
	return fitContent(doc.kind, await readContent(doc, options), budget);
}
