// Drawings on their side, against Word 16.0.20625 (PDF exports of generated files, compatibility
// mode 15 unless said otherwise): a picture of 144 by 72 pt in a paragraph below another.
import { describe, expect, it } from 'vitest';
import {
	createDocument,
	type DocumentModel,
	type InlineImage,
	type PicturePlacement,
} from '../index';
import { createFakeMeasurer, layoutDocumentModel } from './index';
import { turnedFloat } from './turned-frame';

const PT = 96 / 72;

function place(
	rotation: number,
	placement: Partial<PicturePlacement>,
	size = [144, 72],
	mode = 15,
) {
	const image: InlineImage = {
		...{ relId: 'r', partName: 'word/media/a.png', contentType: 'image/png', anchored: true },
		...{ widthPx: size[0]! * PT, heightPx: size[1]! * PT, transform: { rotation } },
		placement: {
			...{ wrap: 'square', wrapText: 'bothSides', relativeFrom: 'column', offsetXPx: 100 * PT },
			...{ relativeFromV: 'paragraph', offsetYPx: 0, wrapSidesPx: { left: 0, right: 0 } },
			...placement,
		} as PicturePlacement,
	};
	const text = (id: string, value: string) => ({
		...{ type: 'paragraph' as const, id, spacing: { line: 240, lineRule: 'exact' as const } },
		runs: [{ text: value, fontSize: 10 }],
	});
	const anchor = text('anchor', 'mmmm '.repeat(200));
	const model: DocumentModel = {
		...createDocument(),
		compatibilityMode: mode,
		blocks: [
			text('one', 'One'),
			{ ...anchor, runs: [{ text: '', image }, ...anchor.runs] } as never,
		],
	};
	const page = layoutDocumentModel(model, createFakeMeasurer()).pages[0]!;
	return { page, float: page.floats![0]! };
}

const points = ({ xPx, yPx }: { xPx: number; yPx: number }) =>
	[xPx, yPx].map((px) => Math.round((px / PT) * 100) / 100);
const TALL = [72, 144];
const onPage = { relativeFrom: 'page', offsetYPx: 40 * PT } as const;

describe('a drawing on its side', () => {
	it('is kept below the top margin by the frame that it takes, in mode 15', () => {
		// Its frame starts 36 pt above the place in the file, which is above the margin at 72 pt.
		expect(points(place(90, {}).float)).toEqual([172, 108]);
		expect(points(place(60, {}).float)).toEqual([172, 108]);
		const { originYPx } = place(90, {}, undefined, 14).float;
		const paragraphPt = points({ xPx: 0, yPx: originYPx })[1]!;
		expect(paragraphPt).toBeLessThan(108);
		expect(points(place(90, {}, undefined, 14).float)).toEqual([172, paragraphPt]);
		// Without text around it, nothing holds it.
		expect(points(place(90, { wrap: 'none' }).float)).toEqual([172, paragraphPt]);
		// Not on its side, the file's place is below the margin already.
		for (const turn of [0, 30, 135, 180, 315])
			expect(points(place(turn, {}).float)).toEqual([172, paragraphPt]);
	});

	it('is aligned by it, also without text around it', () => {
		const top = { relativeFromV: 'margin', alignV: 'top' } as const;
		for (const wrap of ['square', 'none'] as const)
			expect(points(place(90, { ...top, wrap }).float)).toEqual([172, 108]);
		expect(points(place(270, { align: 'right' }).float)[0]).toBe(432);
		expect(points(place(90, { align: 'left' }).float)[0]).toBe(36);
	});

	it('stays on the paper when text goes around it', () => {
		const left = { ...onPage, offsetXPx: 0 };
		expect(points(place(90, left, TALL).float)[0]).toBe(36);
		expect(points(place(90, { ...left, wrap: 'none' }, TALL).float)[0]).toBe(0);
		expect(points(place(90, { ...onPage, offsetXPx: 540 * PT }, TALL).float)[0]).toBe(504);
	});

	it('has the text around that frame', () => {
		const { page } = place(90, { offsetYPx: 40 * PT });
		const anchor = page.columns[0]!.blocks.find(({ blockId }) => blockId === 'anchor')!;
		const line = anchor.kind === 'paragraph' ? anchor.lines[2]! : undefined;
		const edges = line!.fragments
			.filter(({ text }) => text.trim())
			.map(({ xPx, widthPx }) => [xPx / PT, (xPx + widthPx) / PT]);
		// 72 pt wide about the centre of the 144 that start 100 pt into the column.
		expect(edges.some(([start]) => Math.abs(start! - 208) < 0.01)).toBe(true);
		for (const [start, end] of edges) expect(end! <= 136.01 || start! >= 207.99).toBe(true);
	});

	it('leaves a size or place that is a part of the page alone', () => {
		const float = { ...place(0, {}).float, offsetXPercent: 10 } as never;
		expect(turnedFloat(float, 90)).toBe(float);
	});
});

it('keeps every drawing with text around it below the top margin in mode 15', () => {
	const above = { offsetYPx: -60 * PT };
	expect(points(place(0, above).float)[1]).toBe(72);
	expect(points(place(0, { ...above, wrap: 'none' }).float)[1]).toBeLessThan(72);
	expect(points(place(0, above, undefined, 14).float)[1]).toBeLessThan(72);
});
