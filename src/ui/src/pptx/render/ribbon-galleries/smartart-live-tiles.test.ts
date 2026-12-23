import { beforeAll, describe, expect, it } from 'vitest';

import { requireSmartArtBuiltinLayouts } from '../smartart-builtin-layouts';
import { drawnSmartArtTile, drawSmartArtTile } from './smartart-live-tiles';

const SIZE = { width: 56, height: 36 };
let library: Awaited<ReturnType<typeof requireSmartArtBuiltinLayouts>>;
beforeAll(async () => {
	library = await requireSmartArtBuiltinLayouts();
});
const idOf = (title: string) =>
	library.listBuiltinSmartArtLayouts().find((entry) => entry.title === title)!.id;

describe('tiles drawn from the built-in SmartArt layouts', () => {
	it('draws different layouts of one category differently, in the accent it is given', () => {
		const basic = drawSmartArtTile(library, idOf('Basic Block List'), '#112233', SIZE)!;
		const vertical = drawSmartArtTile(library, idOf('Vertical Bullet List'), '#112233', SIZE)!;
		expect(basic).toContain('#112233');
		expect(basic).not.toBe(vertical);
		// The sample's words are bars, never text.
		expect(basic).not.toContain('<text');
	});

	it("fills a layout around one item from that item's children", () => {
		const radial = drawSmartArtTile(library, idOf('Basic Radial'), undefined, SIZE)!;
		expect(radial.match(/<ellipse/gu)!.length).toBeGreaterThanOrEqual(4);
	});

	it('keeps a finished tile per accent, and takes no markup from a colour', () => {
		const id = idOf('Basic Process');
		expect(drawnSmartArtTile(id, '#445566', SIZE)).toBeUndefined();
		const svg = drawSmartArtTile(library, id, '#445566', SIZE);
		expect(drawnSmartArtTile(id, '#445566', SIZE)).toBe(svg);
		expect(drawnSmartArtTile(id, '#665544', SIZE)).toBeUndefined();
		expect(drawSmartArtTile(library, id, '"/><script/>', SIZE)).not.toContain('script');
	});
});
