/** Read the same saved text as the product tools, with at most one short result per file. */
const slideIndices = Array.from({ length: 250 }, (_, index) => index);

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

async function excel(bytes, find) {
	const { readXlsxFilledCells } = await import('ooxml-core/automation');
	const book = await readXlsxFilledCells(bytes, { maxCells: 20_000, hidden: 'omit' });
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

async function powerpoint(bytes, find) {
	const { PptxHandler } = await import('ooxml-core/pptx');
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
			for (const element of slide.elements) {
				const match = find(location, visibleElementText(element), target);
				if (match) return { match, partial };
			}
			const notes = find(location + ' notes', slide.notes, target);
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

if (typeof WorkerGlobalScope !== 'undefined' && self instanceof WorkerGlobalScope) {
	// Like boot.js, avoid the schema library's eval probe when the automation chunk loads.
	(globalThis.__zod_globalConfig ??= {}).jitless = true;
	self.addEventListener('message', async (event) => {
		if (event.origin && event.origin !== self.location.origin) return;
		try {
			self.postMessage(await searchSavedText(event.data));
		} catch {
			// Protected, damaged or over-budget packages do not stop the rest of the search.
			self.postMessage(null);
		}
	});
}
