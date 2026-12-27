import { describe, expect, it } from 'vitest';

import { MAX_HEADER_LENGTH, MAX_PARTS } from './format';
import { isPartDigest, type PartManifest, readManifest, writeManifest } from './part-manifest';

const TYPES = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const digest = 'a'.repeat(32);

const manifest: PartManifest = {
	file: 'fingerprint',
	parts: new Map([
		[
			'rId2',
			{
				type: `${TYPES}/chart`,
				digest,
				names: ['ppt/charts/chart1.xml', 'ppt/embeddings/book.xlsx'],
				chart: 'data',
			},
		],
		['rId3', { type: `${TYPES}/image`, digest: 'b'.repeat(32), names: ['ppt/media/image1.png'] }],
	]),
	links: new Map([['rId4', { type: `${TYPES}/hyperlink`, target: 'https://example.com/' }]]),
	slides: new Set(['rId5']),
};

/** The text of `manifest` with one thing in it changed. */
const changed = (change: (value: Record<string, unknown[]>) => void): string => {
	const value = JSON.parse(writeManifest(manifest)) as Record<string, unknown[]>;
	change(value);
	return JSON.stringify(value);
};

describe('the description of a shared slide', () => {
	it('reads as it was written', () => {
		expect(readManifest(writeManifest(manifest))).toStrictEqual(manifest);
	});

	it('is refused as a whole when anything in it is not valid', () => {
		const entry = (value: Record<string, unknown[]>) => value.p![0] as unknown[];
		for (const text of [
			undefined,
			'',
			'{',
			'null',
			'{"v":2,"t":[],"p":[],"l":[],"s":[]}',
			'{"v":1,"t":[],"p":{},"l":[],"s":[]}',
			changed((value) => (entry(value)[1] = 9)),
			changed((value) => (entry(value)[2] = 'A'.repeat(32))),
			changed((value) => (entry(value)[3] = [])),
			changed((value) => (entry(value)[3] = [7])),
			changed((value) => (entry(value)[3] = Array.from({ length: MAX_PARTS + 1 }, () => 'a'))),
			changed((value) => value.l!.push(['rId9', 0])),
			changed((value) => value.s!.push({})),
			' '.repeat(MAX_HEADER_LENGTH + 1),
		])
			expect(readManifest(text)).toBeUndefined();
	});

	it('knows a digest from another key', () => {
		expect(isPartDigest(digest)).toBeTruthy();
		for (const value of ['__proto__', digest.slice(1), `${digest}a`, digest.toUpperCase(), 1])
			expect(isPartDigest(value)).toBeFalsy();
	});
});
