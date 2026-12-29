import { describe, expect, it } from 'vitest';
import { readVectorOrTiffHeader } from './picture-natural-size';

function buffer(length: number, write: (view: DataView) => void): ArrayBuffer {
	const bytes = new ArrayBuffer(length);
	write(new DataView(bytes));
	return bytes;
}

/** A little-endian TIFF directory: width, height and, when `dpi` is given, its resolution. */
function tiff(width: number, height: number, dpi?: number, unit = 2): ArrayBuffer {
	return buffer(120, (view) => {
		view.setUint16(0, 0x4949);
		view.setUint16(2, 42, true);
		view.setUint32(4, 8, true);
		const entries: [number, number, number][] = [
			[256, 3, width],
			[257, 3, height],
			...(dpi
				? ([
						[282, 5, 100],
						[283, 5, 100],
						[296, 3, unit],
					] as [number, number, number][])
				: []),
		];
		view.setUint16(8, entries.length, true);
		entries.forEach(([tag, type, value], index) => {
			const at = 10 + index * 12;
			view.setUint16(at, tag, true);
			view.setUint16(at + 2, type, true);
			view.setUint32(at + 4, 1, true);
			if (type === 3) view.setUint16(at + 8, value, true);
			else view.setUint32(at + 8, value, true);
		});
		view.setUint32(100, dpi ?? 0, true);
		view.setUint32(104, 1, true);
	});
}

describe('readVectorOrTiffHeader', () => {
	it('sizes a TIFF by its resolution, as PowerPoint inserts it', () => {
		// PowerPoint 16 gives 300 x 200 at 150 dpi a size of 144 x 96 pt, 192 x 128 px.
		expect(readVectorOrTiffHeader(tiff(300, 200, 150))).toMatchObject({
			type: 'image/tiff',
			pixelWidth: 300,
			width: 192,
			height: 128,
		});
		expect(readVectorOrTiffHeader(tiff(300, 200))).toMatchObject({ width: 300, height: 200 });
		expect(readVectorOrTiffHeader(tiff(254, 254, 100, 3))).toMatchObject({ width: 96 });
	});

	it('sizes an EMF by its frame and a placeable WMF by its units per inch', () => {
		const emf = buffer(108, (view) => {
			view.setUint32(0, 1, true);
			view.setUint32(40, 0x464d4520, true);
			view.setInt32(32, 2540, true);
			view.setInt32(36, 1270, true);
		});
		expect(readVectorOrTiffHeader(emf)).toEqual({ type: 'image/x-emf', width: 96, height: 48 });
		const wmf = buffer(40, (view) => {
			view.setUint32(0, 0x9ac6cdd7, true);
			view.setInt16(10, 1440, true);
			view.setInt16(12, 960, true);
			view.setUint16(14, 480, true);
		});
		expect(readVectorOrTiffHeader(wmf)).toEqual({ type: 'image/x-wmf', width: 288, height: 192 });
	});

	it('names a WMF without a placeable header, without a size', () => {
		const wmf = buffer(24, (view) => {
			view.setUint16(0, 1, true);
			view.setUint16(2, 9, true);
			view.setUint16(4, 0x300, true);
		});
		expect(readVectorOrTiffHeader(wmf)).toEqual({ type: 'image/x-wmf' });
	});

	it('leaves other and damaged files alone', () => {
		expect(readVectorOrTiffHeader(new ArrayBuffer(100))).toBeUndefined();
		expect(readVectorOrTiffHeader(tiff(300, 200, 150).slice(0, 20))).toBeUndefined();
	});
});
