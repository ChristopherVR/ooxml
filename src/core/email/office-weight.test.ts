import { expect, it } from 'vitest';
import type { Block, DocumentModel } from '../docx/model';
import { OfficeSizeError } from './office-size';
import { DeckWeight, StoryWeight } from './office-weight';

const LIMITS = { items: 10, characters: 100 };
let id = 0;
const paragraph = (text = '', runs = 1): Block => ({
	type: 'paragraph',
	id: `p${id++}`,
	runs: Array.from({ length: runs }, () => ({ text })),
});
const paragraphs = (count: number) => Array.from({ length: count }, () => paragraph('', 0));
const model = (blocks: Block[], header: Block[] = []) =>
	({
		blocks,
		warnings: [],
		sections: [{ headers: { default: { blocks: header } } }],
	}) as unknown as DocumentModel;

it('counts the body once and the header on every page', () => {
	expect(() => new StoryWeight(model(paragraphs(10)), LIMITS)).not.toThrow();
	expect(() => new StoryWeight(model(paragraphs(11)), LIMITS)).toThrow(OfficeSizeError);
	// The reader gives an empty paragraph a run of its own, which adds nothing.
	const single = Array.from({ length: 10 }, () => paragraph());
	expect(() => new StoryWeight(model(single), LIMITS)).not.toThrow();
	const weight = new StoryWeight(model(paragraphs(9), paragraphs(2)), LIMITS);
	expect(() => weight.check(5)).not.toThrow();
	expect(() => weight.check(6)).toThrow(OfficeSizeError);
	const long = new StoryWeight(model([], [paragraph('x'.repeat(40))]), LIMITS);
	expect(() => long.check(2)).not.toThrow();
	expect(() => long.check(3)).toThrow(OfficeSizeError);
});

it('counts a first-page header once for each section', () => {
	const slot = (count: number) => ({ blocks: paragraphs(count) });
	const sections = (count: number, more: object = {}) =>
		({
			blocks: [],
			warnings: [],
			sections: Array.from({ length: count }, (_, index) => ({
				titlePage: true,
				...(!index && { headers: { first: slot(3), default: slot(1) } }),
				...more,
			})),
		}) as unknown as DocumentModel;
	const one = new StoryWeight(sections(1), LIMITS);
	expect(() => one.check(7)).not.toThrow();
	expect(() => one.check(8)).toThrow(OfficeSizeError);
	// The later sections take over the header of the first, on no more pages than there are.
	const four = new StoryWeight(sections(4), LIMITS);
	expect(() => four.check(2)).not.toThrow();
	expect(() => four.check(3)).toThrow(OfficeSizeError);
	// Without a different first page it is never drawn.
	const plain = new StoryWeight(sections(4, { titlePage: false }), LIMITS);
	expect(() => plain.check(10)).not.toThrow();
});

it('counts cells, nested tables and text boxes', () => {
	const cell = (blocks: Block[]) => ({ paragraphs: [], sourceBlocks: blocks });
	const table = (blocks: Block[]) =>
		({ type: 'table', id: `t${id++}`, rows: [[cell(blocks)]] }) as unknown as Block;
	// Two cells and the paragraphs.
	expect(() => new StoryWeight(model([table([table(paragraphs(8))])]), LIMITS)).not.toThrow();
	expect(() => new StoryWeight(model([table([table(paragraphs(9))])]), LIMITS)).toThrow();
	const box = (count: number) =>
		({
			type: 'paragraph',
			id: 'box',
			runs: [{ text: '', image: { textBoxContent: { blocks: paragraphs(count) } } }],
		}) as unknown as Block;
	expect(() => new StoryWeight(model([box(7)]), LIMITS)).not.toThrow();
	expect(() => new StoryWeight(model([box(9)]), LIMITS)).toThrow();
});

it('counts the shapes of every slide, read or drawn, once', () => {
	const shapes = (count: number) => Array.from({ length: count }, () => ({}));
	const read = new DeckWeight(LIMITS);
	for (let slide = 0; slide < 2; slide++) read.loaded(shapes(5));
	// The same slides are not counted again when they are drawn.
	expect(() => read.drawn(shapes(5))).not.toThrow();
	expect(() => read.loaded(shapes(1))).toThrow(OfficeSizeError);
	const large = new DeckWeight(LIMITS, { items: 4, characters: 100 });
	expect(() => large.loaded(shapes(4))).not.toThrow();
	expect(() => large.loaded(shapes(5))).toThrow(OfficeSizeError);
	const drawn = new DeckWeight(LIMITS);
	drawn.drawn(shapes(10));
	expect(() => drawn.drawn(shapes(1))).toThrow(OfficeSizeError);
});

it('counts groups, tables and text of a slide', () => {
	const weigh = (element: Parameters<DeckWeight['drawn']>[0][number]) => () =>
		new DeckWeight(LIMITS).drawn([element]);
	expect(weigh({ children: Array.from({ length: 9 }, () => ({})) })).not.toThrow();
	expect(weigh({ children: Array.from({ length: 10 }, () => ({})) })).toThrow();
	const cells = Array.from({ length: 5 }, () => ({ text: '' }));
	expect(weigh({ tableData: { rows: [{ cells }] } })).not.toThrow();
	expect(weigh({ tableData: { rows: [{ cells }, { cells }] } })).toThrow();
	expect(weigh({ text: 'x'.repeat(100) })).not.toThrow();
	expect(weigh({ text: 'x'.repeat(101) })).toThrow();
	expect(weigh({ textSegments: [{ text: 'x'.repeat(101) }] })).toThrow();
	// Ten formatted runs weigh as much as a shape.
	const segments = (length: number) => Array.from({ length }, () => ({ text: '' }));
	expect(weigh({ textSegments: segments(90) })).not.toThrow();
	expect(weigh({ textSegments: segments(91) })).toThrow();
});
