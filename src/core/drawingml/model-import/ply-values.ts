import { damaged } from './source-model';
import type { PlyHeader, PlyScalar } from './ply-header';
import { finiteNumber } from './text-lines';

/** Reads the values of a PLY file one after another, whichever way they are written. */
export interface PlyValues {
	next(type: PlyScalar): number;
	/** Fails when fewer than `count` more values can follow, before memory is set aside for them. */
	expect(count: number): void;
}

const SIZES: Readonly<Record<PlyScalar, number>> = {
	i1: 1,
	u1: 1,
	i2: 2,
	u2: 2,
	i4: 4,
	u4: 4,
	f4: 4,
	f8: 8,
};

export function plyValues(bytes: Uint8Array, header: PlyHeader): PlyValues {
	const data = bytes.subarray(header.end);
	return header.format === 'ascii'
		? textValues(data)
		: binaryValues(data, header.format === 'little');
}

function binaryValues(bytes: Uint8Array, little: boolean): PlyValues {
	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	let at = 0;
	const read = (type: PlyScalar, offset: number): number => {
		switch (type) {
			case 'i1':
				return view.getInt8(offset);
			case 'u1':
				return view.getUint8(offset);
			case 'i2':
				return view.getInt16(offset, little);
			case 'u2':
				return view.getUint16(offset, little);
			case 'i4':
				return view.getInt32(offset, little);
			case 'u4':
				return view.getUint32(offset, little);
			case 'f4':
				return view.getFloat32(offset, little);
			case 'f8':
				return view.getFloat64(offset, little);
		}
	};
	return {
		next(type) {
			const start = at;
			at += SIZES[type];
			if (at > bytes.length) damaged('The PLY file is cut short.');
			const value = read(type, start);
			return Number.isFinite(value)
				? value
				: damaged('The PLY file holds a number that is not finite.');
		},
		expect(count) {
			if (count > bytes.length - at) damaged('The PLY file is cut short.');
		},
	};
}

function textValues(bytes: Uint8Array): PlyValues {
	const text = new TextDecoder('latin1').decode(bytes);
	let at = 0;
	return {
		next() {
			while (at < text.length && text.charCodeAt(at) <= 32) at++;
			const start = at;
			while (at < text.length && text.charCodeAt(at) > 32) at++;
			if (at === start) damaged('The PLY file is cut short.');
			return finiteNumber(text.slice(start, at));
		},
		expect(count) {
			// Each value is a digit and, but for the last, a space.
			if (count * 2 - 1 > text.length - at) damaged('The PLY file is cut short.');
		},
	};
}
