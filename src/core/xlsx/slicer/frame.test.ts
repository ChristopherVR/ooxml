import { describe, expect, it } from 'vitest';
import type { DrawingAnchor, DrawingObject } from '../model';
import { nextFrameId, slicerFrameXml } from './frame-xml';

const anchor: DrawingAnchor = {
	from: { col: 1, row: 1, colOffset: 0, rowOffset: 0 },
	to: { col: 4, row: 10, colOffset: 0, rowOffset: 0 },
};
const box = { x: 0, y: 0, cx: 100, cy: 100 };
const ids = (xml: string) => [...xml.matchAll(/<xdr:cNvPr id="(\d+)" name="([^"]*)"/g)];

describe('slicer frame fallback', () => {
	it.each(['slicer', 'timeline'] as const)(
		'gives the %s fallback shape the id and name of its frame',
		(kind) => {
			const first = slicerFrameXml(kind, 'Region & "x"', 3, anchor, box);
			const second = slicerFrameXml(kind, 'Year', 4, anchor, box);
			expect(first).not.toContain('id="0"');
			expect(ids(first).map((match) => [match[1], match[2]])).toEqual([
				['3', 'Region &amp; &quot;x&quot;'],
				['3', 'Region &amp; &quot;x&quot;'],
			]);
			expect(ids(second).map((match) => match[1])).toEqual(['4', '4']);
		},
	);

	it('writes a name with characters XML cannot carry, or that it would change, as text', () => {
		const xml = slicerFrameXml('slicer', 'a\ufffeb\ud800\nc>', 3, anchor, box);
		expect(ids(xml).map((match) => match[2])).toEqual(['ab&#10;c&gt;', 'ab&#10;c&gt;']);
	});

	it('numbers a new frame after the others, whatever a drawing calls itself', () => {
		const drawing = (id: string) =>
			({ sourceXml: `<xdr:sp><xdr:cNvPr id="${id}" name="x"/></xdr:sp>` }) as DrawingObject;
		expect(nextFrameId([])).toBe(2);
		expect(nextFrameId([drawing('7'), drawing('3')])).toBe(8);
		expect(nextFrameId([drawing('4294967295'), drawing('9'.repeat(400))])).toBe(2);
		expect(slicerFrameXml('slicer', 'a', Number.NaN, anchor, box)).toContain('cNvPr id="0"');
	});
});
