/** Search and preview read the same prefix of a large deck. */
const slideIndices = Array.from({ length: 250 }, (_, index) => index);

export async function visibleCells(bytes) {
	const { readXlsxFilledCells } = await import('ooxml-core/automation');
	return readXlsxFilledCells(bytes, { maxCells: 20_000, hidden: 'omit' });
}

export async function powerpoint(bytes, visit, titlesOnly = false) {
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
		}
		return { partial };
	} finally {
		handler.dispose();
	}
}
