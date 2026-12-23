import { describe, expect, it } from 'vitest';
import { signedTwips, twips, type DocumentModel } from '../index';
import { adaptDocumentModel } from './adapter';
import type { LayoutParagraph, LayoutRun } from './input';
import type { TextMeasurer } from './measure';
import { layoutParagraph } from './paragraph-layout';
import { placeTab } from './tab-stops';
import { at } from './test-helpers';

// 10px per character, 20px lines.
const measurer: TextMeasurer = { widthOf: (text) => text.length * 10, lineHeightOf: () => 20 };
const noop = () => {};
const paragraph = (text: string, extra: Partial<LayoutParagraph> = {}): LayoutParagraph => ({
	kind: 'paragraph',
	id: 'p',
	runs: [{ text }],
	...extra,
});
const fragmentsOf = (result: ReturnType<typeof layoutParagraph>) =>
	at(result.lines, 0).fragments.map(({ text, xPx, widthPx, leader }) => ({
		text,
		xPx,
		widthPx,
		...(leader ? { leader } : {}),
	}));

describe('tab stops', () => {
	it('advances to custom, hanging and default stops', () => {
		const stops = [{ posPx: 100, align: 'left' as const }];
		expect(placeTab(30, stops, undefined, 0, 0)).toEqual({ widthPx: 70 });
		expect(placeTab(30, [], 48, 0, 0)).toEqual({ widthPx: 18 });
		// Past the last custom stop, default stops every half inch (48px) apply.
		expect(placeTab(110, stops, undefined, 0, 0)).toEqual({ widthPx: 34 });
		expect(placeTab(10, [{ posPx: 100, align: 'clear' }], undefined, 0, 0)).toEqual({
			widthPx: 38,
		});
	});

	it('stops at the hanging indent before a custom stop just past it', () => {
		// Word 16: hanging indent at 1166 twips, a left stop 1, 4 or 20 twips later: the text after
		// the tab starts at the indent; a centre stop at the indent itself takes the tab.
		const hanging = 1166 / 15;
		for (const twips of [1167, 1170, 1186])
			expect(
				placeTab(30, [{ posPx: twips / 15, align: 'left' }], hanging, 0, 0).widthPx,
			).toBeCloseTo(hanging - 30, 6);
		expect(placeTab(30, [{ posPx: hanging, align: 'center' }], hanging, 20, 0).widthPx).toBeCloseTo(
			hanging - 10 - 30,
			6,
		);
	});

	it('right-aligns text at a right stop with a dot leader, like a TOC entry', () => {
		const result = layoutParagraph(
			paragraph('Intro\t12', { tabStops: [{ posPx: 200, align: 'right', leader: 'dot' }] }),
			200,
			measurer,
			noop,
		);
		expect(fragmentsOf(result)).toEqual([
			{ text: 'Intro', xPx: 0, widthPx: 50 },
			{ text: '', xPx: 50, widthPx: 130, leader: 'dot' },
			{ text: '12', xPx: 180, widthPx: 20 },
		]);
	});

	it('keeps a tab whose stop is the right margin on a line with a negative indent', () => {
		// The stop (9638 twips) is the text width; the line starts 284 twips into the margin.
		const result = layoutParagraph(
			paragraph('Name : \t', {
				indentLeftTwips: signedTwips(-284),
				tabStops: [{ posPx: 9638 / 15, align: 'left', leader: 'dot' }],
			}),
			9638 / 15,
			measurer,
			noop,
		);
		expect(result.lines).toHaveLength(1);
		const { fragments } = at(result.lines, 0);
		const leader = at(fragments, fragments.length - 1);
		expect(leader.leader).toBe('dot');
		expect(leader.xPx + leader.widthPx).toBeCloseTo(9638 / 15, 6);
	});

	it('centers and decimal-aligns text at their stops', () => {
		const centered = layoutParagraph(
			paragraph('\tabcd', { tabStops: [{ posPx: 100, align: 'center' }] }),
			200,
			measurer,
			noop,
		);
		expect(at(at(centered.lines, 0).fragments, 1).xPx).toBe(80);
		const decimal = layoutParagraph(
			paragraph('\t123.45', { tabStops: [{ posPx: 100, align: 'decimal' }] }),
			200,
			measurer,
			noop,
		);
		expect(at(at(decimal.lines, 0).fragments, 1).xPx).toBe(70);
	});

	it('fills the line from a centre or decimal tab whose text cannot fit even moved (#442)', () => {
		// Moved to end at 200, the text would need 30 + 220 px: the tab takes no width.
		expect(placeTab(30, [{ posPx: 100, align: 'center' }], undefined, 220, 0, 48, 200)).toEqual({
			widthPx: 0,
			flush: true,
		});
		// The words that fit after it end at the margin, and the next one wraps.
		const result = layoutParagraph(
			paragraph('ab\tcd ef gh ij', { tabStops: [{ posPx: 60, align: 'center' }] }),
			95,
			measurer,
			noop,
		);
		expect(fragmentsOf(result).map(({ text, xPx }) => [text, xPx])).toEqual([
			['ab', 0],
			['', 20],
			['cd', 45],
			[' ', 65],
			['ef', 75],
		]);
		expect(at(at(result.lines, 1).fragments, 0)).toMatchObject({ text: 'gh', xPx: 0 });
	});

	it('sends a positional tab to its point on the line, regardless of custom tab stops', () => {
		const right = { alignment: 'right', relativeTo: 'margin' } as const;
		const runs = (tab: LayoutRun['positionalTab'], after = 'Page') => [
			{ text: 'Title' },
			{ text: '\t', positionalTab: tab },
			{ text: after },
		];
		const atMargin = layoutParagraph(
			{
				kind: 'paragraph',
				id: 'p',
				runs: runs({ ...right, leader: 'dot' }),
				tabStops: [{ posPx: 100, align: 'left' }],
				indentRightTwips: signedTwips(1440),
			},
			300,
			measurer,
			noop,
		);
		expect(fragmentsOf(atMargin)).toEqual([
			{ text: 'Title', xPx: 0, widthPx: 50 },
			{ text: '', xPx: 50, widthPx: 114, leader: 'dot' },
			{ text: 'Page', xPx: 164, widthPx: 40 },
		]);
		const centered = layoutParagraph(
			{
				kind: 'paragraph',
				id: 'p',
				runs: runs({ alignment: 'center', relativeTo: 'margin' }, 'Mid'),
			},
			300,
			measurer,
			noop,
		);
		expect(at(at(centered.lines, 0).fragments, 2).xPx).toBe(135);
		const atIndent = layoutParagraph(
			{
				kind: 'paragraph',
				id: 'p',
				runs: runs({ alignment: 'right', relativeTo: 'indent' }),
				indentLeftTwips: signedTwips(1440),
				indentRightTwips: signedTwips(1440),
			},
			400,
			measurer,
			noop,
		);
		// The indents are 96px each, so the text ends at 304px.
		expect(at(at(atIndent.lines, 0).fragments, 2).xPx).toBe(264);
	});

	it('aligns a positional tab to the closer of the indent and the margin, as Word does', () => {
		const lay = (runs: LayoutRun[], extra: Partial<LayoutParagraph>) =>
			layoutParagraph({ kind: 'paragraph', id: 'p', runs, ...extra }, 300, measurer, noop);
		// A paragraph reaching past the margins: its indent-relative tab stops at the margin.
		const wide = lay(
			[
				{ text: 'Title' },
				{ text: '\t', positionalTab: { alignment: 'right', relativeTo: 'indent' } },
				{ text: 'Page' },
			],
			{ indentLeftTwips: signedTwips(-1440), indentRightTwips: signedTwips(-1440) },
		);
		expect(at(at(wide.lines, 0).fragments, 2)).toMatchObject({ text: 'Page', xPx: 260 });
		const hanging = lay(
			[
				{ text: '\t', positionalTab: { alignment: 'left', relativeTo: 'indent' } },
				{ text: 'Text' },
			],
			{ indentLeftTwips: signedTwips(-1440) },
		);
		expect(at(at(hanging.lines, 0).fragments, 1)).toMatchObject({ text: 'Text', xPx: 0 });
		// An indented paragraph: a tab to the left margin leaves its text at the indent.
		const left = { alignment: 'left', relativeTo: 'margin' } as const;
		const first = lay([{ text: '\t', positionalTab: left }, { text: 'Text' }], {
			indentLeftTwips: signedTwips(1440),
		});
		expect(first.lines).toHaveLength(1);
		expect(at(at(first.lines, 0).fragments, 1)).toMatchObject({ text: 'Text', xPx: 96 });
		const after = lay([{ text: 'Title' }, { text: '\t', positionalTab: left }, { text: 'Text' }], {
			indentLeftTwips: signedTwips(1440),
		});
		expect(after.lines).toHaveLength(2);
		expect(at(at(after.lines, 1).fragments, 1)).toMatchObject({ text: 'Text', xPx: 96 });
	});

	it('centers an indent-relative positional tab between the left indent and the right margin', () => {
		const result = layoutParagraph(
			{
				kind: 'paragraph',
				id: 'p',
				indentLeftTwips: signedTwips(1440),
				indentRightTwips: signedTwips(1440),
				runs: [
					{ text: 'Title' },
					{ text: '\t', positionalTab: { alignment: 'center', relativeTo: 'indent' } },
					{ text: 'Mid' },
				],
			},
			400,
			measurer,
			noop,
		);
		expect(at(at(result.lines, 0).fragments, 2)).toMatchObject({ text: 'Mid', xPx: 233 });
	});

	it('carries the positional tab of a run into layout', () => {
		const positionalTab = { alignment: 'right', relativeTo: 'margin', leader: 'dot' } as const;
		const model: DocumentModel = {
			blocks: [
				{
					type: 'paragraph',
					id: 'p',
					runs: [{ text: 'Title' }, { text: '\t', positionalTab }, { text: 'Page' }],
				},
			],
			page: {
				width: 816,
				height: 1056,
				marginTop: 96,
				marginRight: 96,
				marginBottom: 96,
				marginLeft: 96,
			},
			warnings: [],
		};
		const adapted = at(at(adaptDocumentModel(model).sections, 0).blocks as LayoutParagraph[], 0);
		expect(at(adapted.runs, 1)).toMatchObject({ text: '\t', positionalTab });
	});

	it('moves a positional tab to the next line when the line is already past its point', () => {
		const result = layoutParagraph(
			{
				kind: 'paragraph',
				id: 'p',
				runs: [
					{ text: 'A_rather_long_title' },
					{ text: '\t', positionalTab: { alignment: 'center', relativeTo: 'margin' } },
					{ text: 'X' },
				],
			},
			300,
			measurer,
			noop,
		);
		expect(result.lines).toHaveLength(2);
		expect(at(result.lines, 1).fragments.find((fragment) => fragment.text === 'X')).toMatchObject({
			xPx: 145,
		});
	});

	it('lays out list labels in the hanging indent from the numbering definition', () => {
		const model: DocumentModel = {
			blocks: [
				{ type: 'paragraph', id: 'l', runs: [{ text: 'Item' }], numbering: { numId: 1, level: 0 } },
			],
			page: {
				width: 816,
				height: 1056,
				marginTop: 96,
				marginRight: 96,
				marginBottom: 96,
				marginLeft: 96,
			},
			warnings: [],
			numberingCatalog: {
				abstractNums: {
					'0': {
						id: '0',
						levels: {
							0: {
								level: 0,
								start: 1,
								numFmt: 'bullet',
								lvlText: '',
								indentLeftTwips: 720,
								hangingTwips: 360,
							},
						},
					},
				},
				nums: { '1': { id: '1', abstractNumId: '0', overrides: {} } },
			} as never,
		};
		const adapted = at(at(adaptDocumentModel(model).sections, 0).blocks as LayoutParagraph[], 0);
		expect(at(adapted.runs, 0)).toMatchObject({ text: '•\t', synthetic: true });
		expect(adapted).toMatchObject({ indentLeftTwips: 720, hangingTwips: 360 });
		const result = layoutParagraph(adapted, 600, measurer, noop);
		// The bullet starts at 24px (720 - 360 twips); its tab reaches the 48px indent.
		expect(fragmentsOf(result)).toEqual([
			{ text: '•', xPx: 24, widthPx: 10 },
			{ text: '', xPx: 34, widthPx: 14 },
			{ text: 'Item', xPx: 48, widthPx: 40 },
		]);
		expect(at(result.lines, 0).sourceStart).toBe(0);
	});
});

describe('tab stops in a right-to-left paragraph', () => {
	// Word 16, M-150 (« Logo partenaire »): a bidi paragraph with a centre stop at 4536 and a right
	// stop at 9072 twips, the text width: Word measures the stops from the right margin, so the text
	// after the right tab ends against the left margin, in its own left-to-right order.
	it('measures the stops from the right margin', () => {
		const result = layoutParagraph(
			paragraph('\t \tLogo partenaire', {
				direction: 'rtl',
				tabStops: [
					{ posPx: 200, align: 'center' },
					{ posPx: 400, align: 'right' },
				],
			}),
			400,
			measurer,
			noop,
		);
		const words = fragmentsOf(result).filter(({ text }) => text.trim() && text !== '\t');
		expect(words.map(({ text }) => text)).toEqual(['Logo', 'partenaire']);
		expect(at(words, 0).xPx).toBeCloseTo(0, 6);
		expect(at(words, 1).xPx).toBeCloseTo(50, 6);
	});

	const drawn = (text: string, widthPx: number, extra: Partial<LayoutParagraph>) =>
		fragmentsOf(
			layoutParagraph(paragraph(text, { direction: 'rtl', ...extra }), widthPx, measurer, noop),
		)
			.filter((part) => part.text.trim())
			.map((part) => [part.text, Math.round(part.xPx)]);

	it('measures them from the right margin when the indents differ', () => {
		expect(
			drawn('\u05d0\u05d0\t\u05d1\u05d1', 400, {
				indentStartTwips: signedTwips(600),
				tabStops: [{ posPx: 200, align: 'left' }],
			}),
		).toEqual([
			['\u05d1\u05d1', 180],
			['\u05d0\u05d0', 340],
		]);
	});

	it('stops at the hanging indent, on the right', () => {
		expect(
			drawn('\u05d0\t\u05d1\u05d1', 400, {
				indentStartTwips: signedTwips(600),
				hangingTwips: twips(600),
			}),
		).toEqual([
			['\u05d1\u05d1', 340],
			['\u05d0', 390],
		]);
	});

	it('justifies the text after the last tab to the left margin', () => {
		const result = drawn(
			'\u05d0\t\u05d1\u05d1 \u05d2\u05d2 \u05d3\u05d3\u05d3\u05d3\u05d3\u05d3',
			100,
			{
				align: 'justify',
				tabStops: [{ posPx: 30, align: 'left' }],
			},
		);
		expect(result.slice(0, 3)).toEqual([
			['\u05d2\u05d2', 0],
			['\u05d1\u05d1', 50],
			['\u05d0', 90],
		]);
	});
});
