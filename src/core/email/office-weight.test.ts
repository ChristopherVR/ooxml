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
const model = (blocks: Block[], header: Block[] = [], first: Block[] = []) =>
	({
		blocks,
		warnings: [],
		sections: [{ headers: { default: { blocks: header }, first: { blocks: first } } }],
	}) as unknown as DocumentModel;

it('counts the body once and the larger header on every page', () => {
	expect(() => new StoryWeight(model(paragraphs(10)), LIMITS)).not.toThrow();
	expect(() => new StoryWeight(model(paragraphs(11)), LIMITS)).toThrow(OfficeSizeError);
	const weight = new StoryWeight(model(paragraphs(9), paragraphs(2), paragraphs(1)), LIMITS);
	expect(() => weight.check(5)).not.toThrow();
	expect(() => weight.check(6)).toThrow(OfficeSizeError);
	const long = new StoryWeight(model([], [paragraph('x'.repeat(40))]), LIMITS);
	expect(() => long.check(2)).not.toThrow();
	expect(() => long.check(3)).toThrow(OfficeSizeError);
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
});
