/** Search and preview read the same prefix of a large deck. */
const slideIndices = Array.from({ length: 250 }, (_, index) => index);
const lineLimit = 160;

/** Literal matching only. Unicode mode keeps the offsets in the original, case-preserving text. */
function excerptFinder(term) {
	const literal = new RegExp(term.replace(/[.*+?^${}()|[\]\\]/gu, '\\$&'), 'iu');
	return (location, text, target) => {
		if (!text) return;
		const index = text.search(literal);
		if (index < 0) return;
		const from = Math.max(0, index - 40);
		const to = index + term.length + 40;
		const excerpt = (from ? '…' : '') + text.slice(from, to) + (to < text.length ? '…' : '');
		return { location: location.slice(0, 80), excerpt, ...(target && { target }) };
	};
}

async function word(bytes, term) {
	const { findDocxText } = await import('ooxml-core/automation');
	// The Word reader joins styled runs, skips deletions and reads tables, notes and headers.
	const { matches, clipped, unsearched } = await findDocxText(bytes, term, { maxResults: 1 });
	const first = matches[0];
	const match = first && {
		location: 'Document text',
		excerpt: first.context.before + first.text + first.context.after,
	};
	// The editor can reveal a body paragraph, including one in a nested table. Other stories
	// have their own id prefix. Run offsets would miss inline objects counted by reveal().
	if (first && /^(?:t\d+-r\d+c\d+(?:-nested\d+-r\d+c\d+)*)?p\d+$/u.test(first.paragraphId))
		match.target = { type: 'paragraph', paragraphId: first.paragraphId };
	return { match, partial: !!(clipped || unsearched) };
}

async function visibleCells(bytes) {
	const { readXlsxFilledCells } = await import('ooxml-core/automation');
	return readXlsxFilledCells(bytes, { maxCells: 20_000, hidden: 'omit' });
}

async function excel(bytes, find) {
	const book = await visibleCells(bytes);
	const partial = book.truncated;
	let sheetName;
	for (const sheet of book.sheets) {
		const sheetIndex = sheet.index;
		sheetName ??= find('Sheet name', sheet.name, { type: 'sheet', sheetIndex });
		for (const cell of sheet.cells) {
			const location = sheet.name + '!' + cell.address;
			const value = cell.value?.error ?? cell.value;
			const match =
				find(location, String(value ?? '')) || (cell.formula && find(location, '=' + cell.formula));
			if (match) {
				match.target = { type: 'cells', sheetIndex, cells: [{ address: cell.address }] };
				return { match, partial };
			}
		}
	}
	return { match: sheetName, partial };
}

async function powerpoint(bytes, visit, titlesOnly = false) {
	const { PptxHandler, deriveSlideTitle } = await import('ooxml-core/pptx');
	const { visibleElementText } = await import('ooxml-core/pptx/editor/render/slide-search');
	const handler = new PptxHandler();
	try {
		const positions = [];
		const deck = await handler.load(new Uint8Array(bytes).buffer, {
			slideIndices,
			onSlideLoaded: ({ index }) => {
				positions.push(index);
			},
			eagerDecodeImages: false,
			limits: { maxShapes: 50_000, maxUncompressedBytes: 128 * 1024 * 1024 },
		});
		const slides = deck.slides.slice(0, slideIndices.length);
		const partial = slides.length < (deck.totalSlideCount ?? deck.slides.length);
		for (const [index, slide] of slides.entries()) {
			if (slide.hidden) continue;
			// The loader reports deck positions including hidden slides. A missing part can
			// shift the editor's array, so omit that jump. Whole JSON decks have no callback.
			const slideIndex = positions[index] ?? index;
			const target = slideIndex === index ? { type: 'slide', slideIndex } : undefined;
			const location = 'Slide ' + (slideIndex + 1);
			if (titlesOnly) {
				// Decks built from text boxes often have no title placeholder.
				const elements = slide.elements.filter((element) => !element.hidden);
				let title = deriveSlideTitle({ elements });
				for (const element of elements) {
					if (title) break;
					title = visibleElementText(element)
						.trim()
						.split(/[\r\n]/u, 1)[0];
				}
				if (visit(location, title, target)) break;
				continue;
			}
			for (const element of slide.elements) {
				const match = visit(location, visibleElementText(element), target);
				if (match) return { match, partial };
			}
			const notes = visit(location + ' notes', slide.notes, target);
			if (notes) return { match: notes, partial };
		}
		return { partial };
	} finally {
		handler.dispose();
	}
}

async function visio(bytes, term, find) {
	const { parseVsdx, resolveVisioPageVisibility } = await import('ooxml-core/visio');
	const { indexDocumentText, searchDocumentText } = await import('ooxml-core/visio/ui');
	const model = await parseVsdx(bytes);
	const index = indexDocumentText(model);
	const result = searchDocumentText(index, term).results[0];
	if (!result) return { partial: index.truncated };
	const page = model.pages[result.pageIndex];
	// Visio's normal preview starts at the shape's first character. Centre ours on the hit.
	const entry = resolveVisioPageVisibility(page).find(
		({ hidden, shape }) => !hidden && shape.id === result.shapeId,
	);
	const match = find(page.name || 'Page ' + (result.pageIndex + 1), entry?.shape.text.plainText, {
		type: 'shape_text',
		pageId: result.pageId,
		shapeId: result.shapeId,
	});
	return { match, partial: index.truncated || !match };
}

/** A match's optional target is valid only for the saved revision the library supplied. */
export async function searchSavedText({ kind, bytes, term }) {
	if (!term || term.length > 256) throw new Error('Invalid search text.');
	if (kind === 'docx') return word(bytes, term);
	const find = excerptFinder(term);
	if (kind === 'xlsx') return excel(bytes, find);
	if (kind === 'pptx') return powerpoint(bytes, find);
	if (kind === 'vsdx') return visio(bytes, term, find);
	throw new Error('Unsupported document.');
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
		if (items.length === 12) {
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
