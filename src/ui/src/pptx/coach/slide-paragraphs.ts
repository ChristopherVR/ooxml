import type { PptxElement, PptxSlide } from 'ooxml-core/pptx';
import type { CoachSlide } from 'ooxml-core/speech';

/** Text that everybody says, or nobody reads out. */
const LEFT_OUT = new Set(['title', 'ctrtitle', 'ftr', 'dt', 'sldnum', 'hdr']);

function textsOf(elements: readonly PptxElement[]): string[] {
	return elements.flatMap((element) => {
		if (element.type === 'group') return textsOf(element.children);
		if (!('text' in element) || typeof element.text !== 'string' || element.hidden) return [];
		if ('placeholderType' in element && LEFT_OUT.has(String(element.placeholderType).toLowerCase()))
			return [];
		return element.text.split(/[\n\v]/u);
	});
}

/** What a speaker could read out from each slide: the text below its title. */
export const slideParagraphs = (slides: readonly PptxSlide[]): CoachSlide[] =>
	slides.map(({ elements }, index) => ({
		index,
		paragraphs: textsOf(elements).filter((text) => text.trim() !== ''),
	}));
