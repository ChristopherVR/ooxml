/** Search and preview read the same prefix of a large deck. */
const slideIndices = Array.from({ length: 250 }, (_, index) => index);

export async function visibleCells(bytes) {
	const { readXlsxFilledCells } = await import('ooxml-core/automation');
	const { numberToText } = await import('ooxml-core/xlsx');
	const book = await readXlsxFilledCells(bytes, { maxCells: 20_000, hidden: 'omit' });
	const text = (value) =>
		typeof value === 'number' ? numberToText(value) : String(value?.error ?? value ?? '');
	return { ...book, text };
}

const removed = (revision) => revision?.kind === 'delete' || revision?.kind === 'moveFrom';

/** Filter before matching so neither a hit nor its surrounding text can expose a hidden run. */
export async function wordParagraphs(bytes, add, allStories = false) {
	const {
		loadDocx,
		cellSourceBlocks,
		isRunHiddenForReview,
		resolveRunFormatting,
		resolveTableStyleFormatting,
	} = await import('ooxml-core/docx');
	const { model } = await loadDocx(bytes);
	let paragraph = 0;
	let table = 0;
	function visit(blocks, body, location, tableStyleRun) {
		for (const block of blocks) {
			if (block.type === 'paragraph') {
				const context = {
					paragraphStyleId: block.style,
					paragraphCatalog: model.paragraphStyles,
					runCatalog: model.characterStyles,
					tableStyleRun,
				};
				let text = '';
				const boxes = [];
				for (const run of block.runs) {
					if (run.fieldChar || run.fieldCode !== undefined || isRunHiddenForReview(run, 'final'))
						continue;
					if (resolveRunFormatting(run, context).vanish) continue;
					text += run.ruby?.base ?? run.text;
					if (allStories && run.image?.textBoxContent && !run.image.hidden)
						boxes.push(run.image.textBoxContent.blocks);
				}
				// The editor can reveal paragraphs in the body and its tables only.
				const target = body ? { type: 'paragraph', paragraphId: block.id } : undefined;
				if (add(location ?? 'Paragraph ' + ++paragraph, text, target)) return true;
				for (const box of boxes) if (visit(box, false)) return true;
				continue;
			}
			const label = 'Table ' + ++table;
			for (const [r, row] of block.rows.entries()) {
				if (removed(block.rowProperties?.[r]?.revision)) continue;
				for (const [c, cell] of row.entries()) {
					if (cell.cellRevision?.kind === 'cellDelete' || cell.verticalMerge === 'continue')
						continue;
					const style = resolveTableStyleFormatting(
						block.style,
						model.tableStyles,
						block.look,
						r,
						block.rows.length,
						c,
						row.length,
					);
					if (visit(cellSourceBlocks(cell), body, label + ' · Row ' + (r + 1), style.run))
						return true;
				}
			}
		}
		return false;
	}
	if (visit(model.blocks, true) || !allStories) return;
	// Shared headers and footers occur just once. Comments have no story blocks.
	const { findStories } = await import('ooxml-core/docx/ui');
	for (const story of findStories(model)) {
		if (story.blocks && visit(story.blocks, false)) break;
	}
}

// Enumerate chart positions within a visible slide. A hidden group hides its children too.
function* visibleCharts(elements) {
	for (const element of elements) {
		if (element.hidden) continue;
		if (element.type === 'group') yield* visibleCharts(element.children);
		else if (element.type === 'chart') yield element.chartData;
	}
}

export async function powerpoint(bytes, visit, { titlesOnly = false, chart } = {}) {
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
				if (visit(location, visibleElementText(element), target)) return { partial };
			}
			if (visit(location + ' notes', slide.notes, target)) return { partial };
			if (chart) {
				let number = 0;
				for (const data of visibleCharts(slide.elements)) {
					if (chart(location + ' · Chart ' + ++number, data)) return { partial };
				}
			}
		}
		return { partial };
	} finally {
		handler.dispose();
	}
}

export async function previewShapes(bytes, add) {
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
