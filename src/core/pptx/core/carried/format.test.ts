import { describe, expect, it } from 'vitest';

import {
	asForeignParts,
	carrierName,
	filterCarriedLinks,
	isCarrier,
	mayBeCarried,
	readCarried,
	readCarriedHeader,
	writeCarried,
	type CarriedHeader,
	type CarriedPart,
} from './format';

const TYPES = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const part = (name: string, more: Partial<CarriedPart> = {}): CarriedPart => ({
	part: name,
	type: `${TYPES}/image`,
	data: 'AAAA',
	...more,
});
const header: CarriedHeader = {
	v: 1,
	relations: [{ id: 'rId1', type: `${TYPES}/image`, part: 'carried/a/ppt/media/a.png' }],
	links: [
		{ id: 'rId2', type: `${TYPES}/hyperlink`, target: 'https://example.test/' },
		{ id: 'rId3', type: `${TYPES}/image`, target: 'https://example.test/a.png' },
	],
	chart: 'digest',
};

describe('the text of carried parts', () => {
	it('reads what it wrote', () => {
		const parts = [
			part('carried/a/ppt/media/a.png'),
			part('carried/a/ppt/media/b.png', {
				data: undefined,
				field: 'imageData',
				relations: [{ id: 'rId1', type: `${TYPES}/image`, part: 'carried/a/ppt/media/a.png' }],
			}),
		];
		const text = writeCarried(header, parts);
		expect(mayBeCarried(text)).toBe(true);
		const read = readCarried(text)!;
		expect(read.header).toStrictEqual(header);
		expect([...read.parts.keys()]).toStrictEqual(parts.map(({ part: name }) => name));
		expect(read.parts.get('carried/a/ppt/media/a.png')).toMatchObject({ data: 'AAAA' });
		expect(read.parts.get('carried/a/ppt/media/b.png')).toMatchObject({ field: 'imageData' });
	});

	it.each([
		['no text', 5],
		['other text', 'hello'],
		['another version', '{"v":2,"relations":[],"links":[]}'],
		['a header that does not end', '{"v":1,"relations":['],
		['a list that is none', '{"v":1,"relations":{},"links":[]}'],
		['a relation without a part', '{"v":1,"relations":[{"id":"a","type":"b"}],"links":[]}'],
		['a line that is no part', '{"v":1,"relations":[],"links":[]}\n[]'],
	])('reads nothing of %s', (_name, value) => {
		expect(readCarried(value)).toBeUndefined();
	});

	it('reads nothing of a text with too many or repeated parts, or with two sources of bytes', () => {
		const empty: CarriedHeader = { v: 1, relations: [], links: [] };
		const many = Array.from({ length: 513 }, (_, at) => part(`p${at}`));
		expect(readCarried(writeCarried(empty, many.slice(1)))).toBeDefined();
		expect(readCarried(writeCarried(empty, many))).toBeUndefined();
		expect(readCarried(writeCarried(empty, [part('p'), part('p')]))).toBeUndefined();
		expect(readCarried(writeCarried(empty, [part('p', { field: 'imageData' })]))).toBeUndefined();
		expect(readCarried(writeCarried(empty, [part('p', { data: undefined })]))).toBeUndefined();
	});

	it('bounds the relationships of the header', () => {
		const relations = Array.from({ length: 4097 }, (_, at) => ({
			id: `r${at}`,
			type: 't',
			part: 'p',
		}));
		expect(readCarriedHeader(writeCarried({ v: 1, relations, links: [] }, []))).toBeUndefined();
	});

	it('takes out links and keeps the parts', () => {
		const text = writeCarried(header, [part('p')]);
		expect(filterCarriedLinks(text, () => true)).toBe(text);
		const filtered = readCarried(filterCarriedLinks(text, ({ id }) => id === 'rId2'))!;
		expect(filtered.header.links.map(({ id }) => id)).toStrictEqual(['rId2']);
		expect(filtered.header.chart).toBe('digest');
		expect([...filtered.parts.keys()]).toStrictEqual(['p']);
	});

	it('keeps only hyperlinks of a text from outside, and remembers where it is from', () => {
		const foreign = readCarried(asForeignParts(writeCarried(header, [part('p')])))!;
		expect(foreign.header.links.map(({ id }) => id)).toStrictEqual(['rId2']);
		expect(foreign.header.foreign).toBe(true);
		expect(foreign.parts.size).toBe(1);
		expect(asForeignParts('{"v":1,"relations":[')).toBeUndefined();
	});

	it('knows the names it gives to sources', () => {
		expect(isCarrier(carrierName('0123456789abcdef0123'))).toBe(true);
		expect(isCarrier('ppt/slides/slide1.xml')).toBe(false);
	});
});
