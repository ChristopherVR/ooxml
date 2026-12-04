import { describe, expect, it } from 'vitest';
import { isMetafilePicture, stripEmfPngPadding } from './metafile-picture';

function emfHeader(records: number): Uint8Array {
	const bytes = new Uint8Array(108);
	const view = new DataView(bytes.buffer);
	view.setUint32(0, 1, true);
	view.setUint32(40, 0x464d4520, true);
	view.setUint32(52, records, true);
	return bytes;
}

function wmfHeader(placeable: boolean): Uint8Array {
	const offset = placeable ? 22 : 0;
	const bytes = new Uint8Array(offset + 24);
	const view = new DataView(bytes.buffer);
	if (placeable) view.setUint32(0, 0x9ac6cdd7, true);
	view.setUint16(offset, 1, true);
	view.setUint16(offset + 2, 9, true);
	view.setUint16(offset + 4, 0x0300, true);
	view.setUint32(offset + 6, 12, true);
	return bytes;
}

describe('isMetafilePicture', () => {
	it('recognises EMF, WMF and placeable WMF headers', () => {
		expect(isMetafilePicture(emfHeader(3))).toBe(true);
		expect(isMetafilePicture(wmfHeader(false))).toBe(true);
		expect(isMetafilePicture(wmfHeader(true))).toBe(true);
	});

	it('rejects other bytes and metafiles over the record budget', () => {
		expect(isMetafilePicture(new Uint8Array(120))).toBe(false);
		expect(isMetafilePicture(Uint8Array.of(0x89, 0x50, 0x4e, 0x47))).toBe(false);
		expect(isMetafilePicture(emfHeader(12_001))).toBe(false);
	});
});

it('strips the zero padding GDI+ writes after a PNG end chunk', () => {
	const end = [0, 0, 0, 0, 0x49, 0x45, 0x4e, 0x44, 0xae, 0x42, 0x60, 0x82];
	const padded = Uint8Array.from([1, 2, ...end, 0, 0]);
	expect([...stripEmfPngPadding(padded, 'image/png')]).toEqual([1, 2, ...end]);
	expect(stripEmfPngPadding(padded, 'image/jpeg')).toBe(padded);
});
