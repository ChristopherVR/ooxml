import { powerpoint, visibleCells } from './content-readers.js';
import { literalSearch } from './search-text.js';

const lineLimit = 160;
const maxItems = 12;

// The Word reader supplies at most 40 code units on either side. Show a clipped boundary
// explicitly, and never leave half a surrogate pair on the edge of an excerpt.
function snippet(before, hit, after) {
	const left =
		before.length >= 40 ? '…' + before.slice(-40).replace(/^[\uDC00-\uDFFF]/u, '') : before;
	const right =
		after.length >= 40 ? after.slice(0, 40).replace(/[\uD800-\uDBFF]$/u, '') + '…' : after;
	return left + hit + right;
}

function excerptFinder(term) {
	const literal = literalSearch(term);
	return (location, text, target) => {
		if (!text) return;
		const index = text.search(literal);
		if (index < 0) return;
		const end = index + term.length;
		const excerpt = snippet(text.slice(0, index), text.slice(index, end), text.slice(end));
		return { location: location.slice(0, 80), excerpt, ...(target && { target }) };
	};
}

async function word(bytes, term, add) {
	const { findDocxText } = await import('ooxml-core/automation');
	// This reader joins styled runs, skips deletions and reads tables, notes and headers.
	const { matches, clipped, unsearched, truncated } = await findDocxText(bytes, term, {
		maxResults: 120,
	});
	const seen = new Set();
	for (const found of matches) {
		if (seen.has(found.paragraphId)) continue;
		seen.add(found.paragraphId);
		const match = {
			location: 'Document text',
			excerpt: snippet(found.context.before, found.text, found.context.after),
		};
		// Only a body or table paragraph can be revealed with the editor's paragraph command.
		if (/^(?:t\d+-r\d+c\d+(?:-nested\d+-r\d+c\d+)*)?p\d+$/u.test(found.paragraphId))
			match.target = { type: 'paragraph', paragraphId: found.paragraphId };
		if (add(match)) break;
	}
	return { partial: !!(clipped || unsearched), truncated };
}

async function excel(bytes, find, add) {
	const book = await visibleCells(bytes);
	const partial = book.truncated;
	for (const sheet of book.sheets) {
		const sheetIndex = sheet.index;
		for (const cell of sheet.cells) {
			const location = sheet.name + '!' + cell.address;
			const value = cell.value?.error ?? cell.value;
			const match =
				find(location, String(value ?? '')) || (cell.formula && find(location, '=' + cell.formula));
			if (match) {
				match.target = { type: 'cells', sheetIndex, cells: [{ address: cell.address }] };
				if (add(match)) return { partial };
			}
		}
	}
	// Prefer cells over sheet names when the same word occurs in both.
	for (const { name, index } of book.sheets) {
		if (add(find('Sheet name', name, { type: 'sheet', sheetIndex: index }))) break;
	}
	return { partial };
}

async function visio(bytes, term, find, add) {
	const { parseVsdx, resolveVisioPageVisibility } = await import('ooxml-core/visio');
	const { indexDocumentText, searchDocumentText } = await import('ooxml-core/visio/ui');
	const model = await parseVsdx(bytes);
	const index = indexDocumentText(model, (shape) => !shape.hidden && !shape.text.hidden);
	const { results, resultsTruncated } = searchDocumentText(index, term);
	let previous, visible;
	for (const result of results) {
		const page = model.pages[result.pageIndex];
		if (previous !== page) {
			previous = page;
			visible = new Map();
			for (const { hidden, shape } of resolveVisioPageVisibility(page)) {
				if (!hidden && !shape.text.hidden) visible.set(shape.id, shape.text.plainText);
			}
		}
		const match = find(page.name || 'Page ' + (result.pageIndex + 1), visible.get(result.shapeId), {
			type: 'shape_text',
			pageId: result.pageId,
			shapeId: result.shapeId,
		});
		if (add(match)) break;
	}
	return { partial: index.truncated, truncated: resultsTruncated };
}

/** The first hit opens directly. Reuse the other locations in Preview without reparsing the file. */
export async function searchSavedText({ kind, bytes, term }) {
	if (!term || term.length > 256) throw new Error('Invalid search text.');
	const items = [];
	let overflow = false;
	function add(item) {
		if (!item) return false;
		if (items.length === maxItems) {
			overflow = true;
			return true;
		}
		items.push(item);
		return false;
	}
	const find = excerptFinder(term);
	let result;
	if (kind === 'docx') result = await word(bytes, term, add);
	else if (kind === 'xlsx') result = await excel(bytes, find, add);
	else if (kind === 'pptx') result = await powerpoint(bytes, (...args) => add(find(...args)));
	else if (kind === 'vsdx') result = await visio(bytes, term, find, add);
	else throw new Error('Unsupported document.');
	const { partial, truncated } = result;
	const passages =
		items.length > 1 || (items.length && truncated)
			? { items, partial: !!(overflow || truncated || partial) }
			: null;
	return { match: items[0], partial, ...(passages && { passages }) };
}

const removed = (revision) => revision?.kind === 'delete' || revision?.kind === 'moveFrom';

async function previewWord(bytes, add) {
	const { loadDocx, cellSourceBlocks, resolveRunFormatting, resolveTableStyleFormatting } =
		await import('ooxml-core/docx');
	const { model } = await loadDocx(bytes);
	let paragraph = 0;
	let table = 0;
	function visit(blocks, location, tableStyleRun) {
		for (const block of blocks) {
			if (block.type === 'paragraph') {
				const context = {
					paragraphStyleId: block.style,
					paragraphCatalog: model.paragraphStyles,
					runCatalog: model.characterStyles,
					tableStyleRun,
				};
				let text = '';
				for (const run of block.runs) {
					if (run.fieldChar || run.fieldCode !== undefined || removed(run.revision)) continue;
					if (!resolveRunFormatting(run, context).vanish) text += run.ruby?.base ?? run.text;
				}
				const target = { type: 'paragraph', paragraphId: block.id };
				if (add(location ?? 'Paragraph ' + ++paragraph, text, target)) return true;
				continue;
			}
			const label = 'Table ' + ++table;
			for (const [r, row] of block.rows.entries()) {
				if (removed(block.rowProperties?.[r]?.revision)) continue;
				for (const [c, cell] of row.entries()) {
					if (removed(cell.cellRevision) || cell.verticalMerge === 'continue') continue;
					const style = resolveTableStyleFormatting(
						block.style,
						model.tableStyles,
						block.look,
						r,
						block.rows.length,
						c,
						row.length,
					);
					if (visit(cellSourceBlocks(cell), label + ' · Row ' + (r + 1), style.run)) return true;
				}
			}
		}
		return false;
	}
	visit(model.blocks);
}

async function previewRows(bytes, add) {
	const { numberToText } = await import('ooxml-core/xlsx');
	const book = await visibleCells(bytes);
	const rowOf = (cell) => /\d+$/u.exec(cell.address)[0];
	for (const { name, index, cells } of book.sheets) {
		for (let i = 0; i < cells.length;) {
			const row = rowOf(cells[i]);
			let first, last;
			let text = '';
			do {
				const cell = cells[i++];
				const cached =
					typeof cell.value === 'number'
						? numberToText(cell.value)
						: String(cell.value?.error ?? cell.value ?? '').trim();
				const value = cached || (cell.formula ? '=' + cell.formula : '');
				if (!value) continue;
				first ??= cell.address;
				last = cell.address;
				if (text.length <= lineLimit) text += (text ? ' · ' : '') + value.replace(/\s+/gu, ' ');
			} while (i < cells.length && rowOf(cells[i]) === row);
			if (!first) continue;
			const location = name + '!' + first + (last === first ? '' : ':' + last);
			if (add(location, text, { type: 'cells', sheetIndex: index, cells: [{ address: first }] }))
				return book.truncated;
		}
	}
	return book.truncated;
}

async function previewShapes(bytes, add) {
	const { parseVsdx, resolveVisioPageVisibility } = await import('ooxml-core/visio');
	const model = await parseVsdx(bytes);
	for (const [index, page] of model.pages.entries()) {
		for (const { shape, hidden } of resolveVisioPageVisibility(page)) {
			if (hidden || shape.text.hidden || (shape.kind === 'group' && shape.groupDisplayMode === 0))
				continue;
			const target = { type: 'shape_text', pageId: page.id, shapeId: shape.id };
			if (add(page.name || 'Page ' + (index + 1), shape.text.plainText, target)) return;
		}
	}
}

/** A small plain-text outline. Stop on the first extra nonempty line. */
export async function previewDocument(kind, bytes) {
	const items = [];
	let partial = false;
	const graphemes = new Intl.Segmenter();
	function clip(text, limit) {
		if (text.length <= limit) return text;
		partial = true;
		const { index } = graphemes.segment(text.slice(0, limit + 1)).containing(limit - 1);
		return text.slice(0, index).trimEnd() + '…';
	}
	function add(location, text, target) {
		const line = text.replace(/\s+/gu, ' ').trim();
		if (!line) return false;
		if (items.length === maxItems) {
			partial = true;
			return true;
		}
		items.push({
			location: clip(location, 80),
			excerpt: clip(line, lineLimit),
			...(target && { target }),
		});
		return false;
	}
	if (kind === 'docx') await previewWord(bytes, add);
	else if (kind === 'xlsx') partial = (await previewRows(bytes, add)) || partial;
	else if (kind === 'pptx') partial = (await powerpoint(bytes, add, true)).partial || partial;
	else if (kind === 'vsdx') await previewShapes(bytes, add);
	else throw new Error('Unsupported document.');
	return { items, partial };
}

if (typeof WorkerGlobalScope !== 'undefined' && self instanceof WorkerGlobalScope) {
	// Like boot.js, avoid the schema library's eval probe when the automation chunk loads.
	(globalThis.__zod_globalConfig ??= {}).jitless = true;
	self.addEventListener('message', async (event) => {
		if (event.origin && event.origin !== self.location.origin) return;
		const preview = event.data?.preview === true;
		try {
			if (preview)
				self.postMessage({ preview: await previewDocument(event.data.kind, event.data.bytes) });
			else self.postMessage(await searchSavedText(event.data));
		} catch {
			// Protected, damaged or over-budget packages do not stop the rest of the search.
			self.postMessage(preview ? { failed: true } : null);
		}
	});
}
