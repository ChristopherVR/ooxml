import { expect, it } from 'vitest';
import type { DocumentModel, Paragraph } from '../index';
import { createFakeMeasurer, layoutDocumentModel } from './index';
import { pxToTwips } from './units';

function paragraph(id: string, lines = 1, options: Partial<Paragraph> = {}): Paragraph {
	return {
		type: 'paragraph',
		id,
		lineSpacingRule: 'exact',
		lineSpacingTwips: pxToTwips(20),
		runs: [{ text: Array.from({ length: lines }, (_, index) => `${id}-${index}`).join('\n') }],
		...options,
	};
}

function paginate(compatibilityMode: number, filler: number, following: Paragraph[]) {
	const model: DocumentModel = {
		compatibilityMode,
		page: {
			width: 500,
			height: 500,
			marginTop: 50,
			marginBottom: 50,
			marginLeft: 50,
			marginRight: 50,
		},
		blocks: [...Array.from({ length: filler }, (_, index) => paragraph(`f${index}`)), ...following],
		warnings: [],
	};
	return layoutDocumentModel(model, createFakeMeasurer()).pages.map((page) =>
		page.columns.flatMap((column) =>
			column.blocks.flatMap((block) =>
				block.kind === 'paragraph' && !block.blockId.startsWith('f')
					? [`${block.blockId}:${block.lines.length}`]
					: [],
			),
		),
	);
}

it('keeps a paragraph with its follower when widow control moves the follower (#636)', () => {
	const kept = paragraph('kept', 1, { keepNext: true });
	expect(paginate(15, 17, [kept, paragraph('next', 3)])).toEqual([[], ['kept:1', 'next:3']]);
	expect(paginate(15, 17, [kept, paragraph('next', 3, { widowControl: false })])).toEqual([
		['kept:1', 'next:2'],
		['next:1'],
	]);
	// A longer follower may split, but one fitting line is still an orphan.
	expect(paginate(15, 18, [kept, paragraph('next', 4)])).toEqual([[], ['kept:1', 'next:4']]);
});

it('keeps the tail of a splittable paragraph with its widow-protected chain (#636)', () => {
	const empty = (id: string) => paragraph(id, 1, { keepNext: true, runs: [] });
	const tail = [empty('a'), empty('b'), paragraph('next', 3)];
	expect(paginate(15, 11, [paragraph('kept', 5, { keepNext: true }), ...tail])).toEqual([
		['kept:3'],
		['kept:2', 'a:1', 'b:1', 'next:3'],
	]);
	expect(
		paginate(15, 11, [paragraph('kept', 5, { keepNext: true, keepLines: true }), ...tail]),
	).toEqual([[], ['kept:5', 'a:1', 'b:1', 'next:3']]);
});

it('moves the whole keep-next chain in modes 11 through 14 and splits it in mode 15 (#637)', () => {
	const chain = [
		paragraph('a', 1, { keepNext: true }),
		paragraph('b', 1, { keepNext: true }),
		paragraph('kept', 5, { keepNext: true }),
		paragraph('next', 8, { keepLines: true }),
	];
	for (const mode of [11, 12, 14]) {
		expect(paginate(mode, 6, chain)).toEqual([[], ['a:1', 'b:1', 'kept:5', 'next:8']]);
	}
	expect(paginate(15, 6, chain)).toEqual([
		['a:1', 'b:1', 'kept:3'],
		['kept:2', 'next:8'],
	]);
});
