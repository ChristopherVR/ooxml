import type { PptxElement, PptxSlideMaster } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { restoreSlideMasters, slideMastersEdited } from './master-history';

const shape = (x: number, extra: object = {}): PptxElement =>
	({ id: 'title', type: 'shape', x, y: 0, width: 10, height: 10, ...extra }) as PptxElement;

function deck(masterX: number, layoutX: number, layouts = ['a', 'b']): PptxSlideMaster[] {
	return [
		{
			path: 'master1',
			name: 'Office',
			elements: [shape(masterX)],
			layouts: layouts.map((path) => ({ path, name: path, elements: [shape(layoutX)] })),
		},
	] as PptxSlideMaster[];
}

describe('slide master history', () => {
	it('puts back shapes and backgrounds, but neither names nor deleted layouts', () => {
		const recorded = deck(1, 2);
		const current = deck(5, 6, ['b', 'c']);
		current[0] = { ...current[0]!, name: 'Renamed', backgroundColor: '#ff0000' };
		const [master] = restoreSlideMasters(current, recorded);
		expect(master).toMatchObject({ name: 'Renamed', elements: [{ x: 1 }] });
		expect(master).not.toHaveProperty('backgroundColor');
		expect(master!.layouts).toMatchObject([
			{ path: 'b', elements: [{ x: 2 }] },
			{ path: 'c', elements: [{ x: 6 }] },
		]);
	});

	it('returns the same masters when there is nothing to put back', () => {
		const current = deck(1, 2);
		expect(restoreSlideMasters(current, [...current])).toBe(current);
		expect(restoreSlideMasters(current, undefined)).toBe(current);
	});

	it('reads a moved shape on a master or layout as an edit', () => {
		expect(slideMastersEdited(deck(1, 2), deck(3, 2))).toBe(true);
		expect(slideMastersEdited(deck(1, 2), deck(1, 3))).toBe(true);
	});

	it('reads neither a reload nor an added or removed layout as an edit', () => {
		expect(slideMastersEdited(deck(1, 2), deck(1, 2, ['b', 'c']))).toBe(false);
		const loaded = (n: number) => [
			{ ...deck(1, 2)[0]!, elements: [shape(1, { imageData: `blob:${n}`, rawXml: { n } })] },
		];
		expect(slideMastersEdited(loaded(1), loaded(2))).toBe(false);
	});
});
