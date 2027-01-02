import { describe, expect, it } from 'vitest';
import { plainPicture } from './index';

const chunk = (type: string, data: number[] = []) => [
	...[0, 0, 0, data.length],
	...[...type].map((letter) => letter.charCodeAt(0)),
	...data,
	...[0, 0, 0, 0],
];
const SIGNATURE = [0x89, 0x50, 0x4e, 0x47, 13, 10, 26, 10];
const START = chunk('IHDR', [1, 2, 3]);
const PIXELS = chunk('IDAT', [4]);
const END = chunk('IEND');
const plainPng = (...chunks: number[][]) =>
	plainPicture('image/png', Uint8Array.from([...SIGNATURE, ...chunks.flat()]));
const bytes = (...chunks: number[][]) => Uint8Array.from([...SIGNATURE, ...chunks.flat()]);

describe('a PNG without what it says besides the picture', () => {
	it('keeps what decides how it looks', () => {
		const look = chunk('gAMA', [0, 0, 1, 1]);
		expect(plainPng(START, look, PIXELS, END)).toEqual(bytes(START, look, PIXELS, END));
	});

	it('leaves out text between what stays, and what follows the end', () => {
		const text = chunk('tEXt', [65]);
		const made = plainPng(text, START, text, text, PIXELS, PIXELS, text, END, text);
		expect(made).toEqual(bytes(START, PIXELS, PIXELS, END));
	});

	it('is none without its end', () => {
		expect(plainPng(START, PIXELS)).toBeUndefined();
		expect(plainPng(START, [0, 0, 9, 9, 73, 68, 65, 84, 0, 0, 0, 0])).toBeUndefined();
	});
});

describe('a JPEG without what it says besides the picture', () => {
	const segment = (marker: number, data: number[]) => [0xff, marker, 0, data.length + 2, ...data];
	const letters = (text: string) => [...text].map((letter) => letter.charCodeAt(0));
	const SCAN = [...segment(0xda, [1]), 7, 0xff, 0, 8];
	const plain = (...parts: number[][]) =>
		plainPicture('image/jpeg', Uint8Array.from([0xff, 0xd8, ...parts.flat()]));
	const jpeg = (...parts: number[][]) => Uint8Array.from([0xff, 0xd8, ...parts.flat()]);
	const table = segment(0xdb, [5, 6]);

	it('leaves out comments and keeps the tables, the profile and the scan', () => {
		const profile = segment(0xe2, letters('ICC_PROFILE\0'));
		const comment = segment(0xfe, letters('ann'));
		const made = plain(comment, profile, comment, table, SCAN, [0xff, 0xd9], [1, 2]);
		expect(made).toEqual(jpeg(profile, table, SCAN, [0xff, 0xd9]));
	});

	it('keeps of the Exif data only how the photo is turned', () => {
		const exif = segment(0xe1, [
			...letters('Exif\0\0MM'),
			...[0, 42, 0, 0, 0, 8, 0, 1],
			...[1, 0x12, 0, 3, 0, 0, 0, 1, 0, 6, 0, 0],
			...letters('a camera'),
		]);
		const made = plain(table, exif, table, SCAN, [0xff, 0xd9])!;
		expect(made.length).toBe(jpeg(table, table, SCAN, [0xff, 0xd9]).length + 36);
		expect(made.subarray(2, 2 + table.length)).toEqual(Uint8Array.from(table));
		expect(made.subarray(2 + table.length + 36)).toEqual(
			Uint8Array.from([...table, ...SCAN, 0xff, 0xd9]),
		);
		expect(new TextDecoder('latin1').decode(made)).not.toContain('camera');
	});
});
