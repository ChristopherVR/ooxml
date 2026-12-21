// Laying out a document again does not measure, tokenize or segment it again. A pass that
// re-measured and re-segmented every word (a grapheme count per word, a tokenizer run per run, a
// font-family string per measure), whether or not any word was overlong, made a long document slow
// to open. This counts those calls per pass on a document of many short paragraphs, so a pass that
// does the work again for unchanged text fails here.
import { afterEach, describe, expect, it, vi } from 'vitest';
import { layoutDocument } from './layout';
import { createLayoutSession } from './layout-session';
import { createFakeMeasurer, type TextMeasurer } from './measure';
import type { LayoutDocumentInput, LayoutParagraph } from './input';
import * as textBreaks from './text-breaks';

vi.mock('./text-breaks', async (importOriginal) => {
	const actual = await importOriginal<typeof import('./text-breaks')>();
	return { ...actual, tokenizeRun: vi.fn(actual.tokenizeRun) };
});

const WORDS = ['alpha', 'beta', 'gamma', 'delta', 'epsilon', 'zeta'];
const PARAGRAPHS = 400;
// Two faces (regular and bold) and, in every fifth paragraph, text the ASCII fast path skips.
const FACES = 2;

function paragraph(index: number, edit = ''): LayoutParagraph {
	const word = (offset: number) => WORDS[(index + offset) % WORDS.length]!;
	const accented = index % 5 === 0 ? ' caf\u00e9' : '';
	return {
		kind: 'paragraph',
		id: `p${index}`,
		runs: [
			{ text: `${word(0)} ${word(1)}${edit}` },
			{ text: ` ${word(2)}${accented}`, bold: true },
		],
	};
}

// A new object for every paragraph on every call, as a host that re-adapts its document gives.
function input(edit?: { index: number; text: string }): LayoutDocumentInput {
	return {
		sections: [
			{
				page: {
					widthPx: 600,
					heightPx: 500,
					marginTopPx: 40,
					marginRightPx: 40,
					marginBottomPx: 40,
					marginLeftPx: 40,
				},
				blocks: Array.from({ length: PARAGRAPHS }, (_, index) =>
					paragraph(index, edit?.index === index ? edit.text : ''),
				),
			},
		],
	};
}

function counted() {
	const fake = createFakeMeasurer();
	const calls = { widthOf: 0, lineHeightOf: 0 };
	const measurer: TextMeasurer = {
		widthOf: (text, font) => (calls.widthOf++, fake.widthOf(text, font)),
		lineHeightOf: (font) => (calls.lineHeightOf++, fake.lineHeightOf(font)),
	};
	return { measurer, calls };
}

const tokenize = vi.mocked(textBreaks.tokenizeRun);

afterEach(() => vi.restoreAllMocks());

describe('layout pass cost', () => {
	it('measures and tokenizes each distinct text once, however many passes lay it out', () => {
		const { measurer, calls } = counted();
		const segments = vi.spyOn(Intl.Segmenter.prototype, 'segment');
		tokenize.mockClear();
		const session = createLayoutSession(measurer);

		const first = session.layoutDocument(input());
		// Every run is tokenized once, and the measurer is asked once per distinct text and face, not
		// once per word of the document (that is well over a thousand here).
		expect(tokenize).toHaveBeenCalledTimes(PARAGRAPHS * 2);
		expect(calls.widthOf).toBeLessThanOrEqual((WORDS.length + 4) * FACES * 2);
		expect(calls.lineHeightOf).toBeLessThanOrEqual(FACES * 2);

		calls.widthOf = 0;
		calls.lineHeightOf = 0;
		tokenize.mockClear();
		segments.mockClear();
		const again = session.layoutDocument(input());
		expect(again).toEqual(first);
		expect(tokenize).not.toHaveBeenCalled();
		expect(segments).not.toHaveBeenCalled();
		expect(calls).toEqual({ widthOf: 0, lineHeightOf: 0 });
	});

	it('lays out only the edited paragraph again, with the output of a fresh layout', () => {
		const { measurer, calls } = counted();
		const session = createLayoutSession(measurer);
		session.layoutDocument(input());
		calls.widthOf = 0;
		tokenize.mockClear();

		const edit = { index: 7, text: ' omega' };
		const edited = session.layoutDocument(input(edit));
		expect(tokenize).toHaveBeenCalledTimes(2);
		// The new word and the spaces beside it; nothing else is measured again.
		expect(calls.widthOf).toBeLessThanOrEqual(4);
		expect(edited).toEqual(layoutDocument(input(edit), createFakeMeasurer()));
	});
});
