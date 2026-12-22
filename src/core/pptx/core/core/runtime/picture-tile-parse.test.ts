import { describe, expect, it } from 'vitest';

import { readPictureTile } from './picture-tile-parse';

const read = (tile: unknown) => readPictureTile({ 'a:tile': tile } as never, 9525);

describe('readPictureTile', () => {
	it('reads a stretched fill as no tile', () => {
		expect(readPictureTile({ 'a:stretch': '' }, 9525)).toEqual({});
		expect(readPictureTile(undefined, 9525)).toEqual({});
	});

	it('reads a tile that says nothing at its default scale', () => {
		expect(read('')).toEqual({ tileScaleX: 1, tileScaleY: 1 });
		expect(read({ '@_flip': 'none' })).toEqual({ tileScaleX: 1, tileScaleY: 1, tileFlip: 'none' });
	});

	it('adds nothing to a tile that names its placement', () => {
		expect(read({ '@_algn': 'ctr' })).toEqual({ tileAlignment: 'ctr' });
		expect(read({ '@_flip': 'xy' })).toEqual({ tileFlip: 'xy' });
		expect(read({ '@_tx': '9525', '@_ty': '-19050', '@_sx': '50000' })).toEqual({
			tileOffsetX: 1,
			tileOffsetY: -2,
			tileScaleX: 0.5,
		});
	});
});
