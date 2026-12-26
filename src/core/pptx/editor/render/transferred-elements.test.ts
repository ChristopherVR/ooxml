/**
 * Elements that go to a viewer in another window over the clipboard of the system. Other programs can
 * read it, so nothing about the file may be in it; and any page can write it, so nothing in it is
 * trusted.
 */
import { readFileSync } from 'node:fs';
import path from 'node:path';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import {
	parseRelationships,
	relationshipsPartFor,
	resolvePartPath,
} from '../../../opc/relationships';
import { readCarried, readCarriedHeader, writeCarried } from '../../core/carried/format';
import { MAX_TRANSFER_ELEMENTS, MAX_TRANSFER_LENGTH } from '../../core/carried/transfer';
import { PptxHandler } from '../../core/PptxHandler';
import type { PptxElement } from '../../core/types';
import { packElements, readTransferredElements } from './transferred-elements';

const FIXTURES = path.resolve(__dirname, '../../__tests__/fixtures');
const fixture = (name: string) => new Uint8Array(readFileSync(path.join(FIXTURES, name)));
const CHARTS = 'e2e/chart-data-fidelity.pptx';
const TYPES = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const SECRET = /C:\\|Merger|Ann Author|file:/u;

async function open(bytes: Uint8Array) {
	const handler = new PptxHandler();
	const { slides } = await handler.load(Uint8Array.from(bytes).buffer);
	const all = slides.flatMap(({ elements }) => elements);
	const find = (type: PptxElement['type']) => all.find((element) => element.type === type)!;
	return { handler, slides, find };
}
type Deck = Awaited<ReturnType<typeof open>>;
const pack = (deck: Deck, ...elements: PptxElement[]) =>
	packElements(elements, deck.handler.copySource()!);

/** Everything in the text as readable text: the parts, and the parts of the workbooks in them. */
async function reveal(text: string): Promise<string> {
	const { elements } = JSON.parse(text) as { elements: PptxElement[] };
	const found = [text];
	const files = elements.flatMap(({ carriedParts }) => [
		...(readCarried(carriedParts)?.parts.values() ?? []),
	]);
	for (const { part, data } of files) {
		const bytes = Buffer.from(data ?? '', 'base64');
		found.push(part, bytes.toString('latin1'));
		if (!part.endsWith('.xlsx')) continue;
		const zip = await JSZip.loadAsync(bytes);
		for (const file of Object.values(zip.files)) found.push(file.name, await file.async('string'));
	}
	return found.join('\n');
}

async function chartDeck(edit: (workbook: JSZip) => Promise<void> | void): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(fixture(CHARTS));
	const books = Object.keys(zip.files).filter((name) => name.endsWith('.xlsx'));
	for (const name of books) {
		const book = await JSZip.loadAsync(await zip.file(name)!.async('uint8array'));
		await edit(book);
		zip.file(name, await book.generateAsync({ type: 'uint8array' }));
	}
	return zip.generateAsync({ type: 'uint8array' });
}

const withFolder = async (book: JSZip): Promise<void> => {
	const change = async (name: string, from: string | RegExp, to: string) =>
		book.file(name, (await book.file(name)!.async('string')).replace(from, to));
	await change(
		'xl/workbook.xml',
		/<sheets>/u,
		'<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x15"><x15ac:absPath url="C:\\Users\\ann\\Merger\\" xmlns:x15ac="http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac"/></mc:Choice></mc:AlternateContent><sheets>',
	);
	book.file('docProps/core.xml', '<cp><creator>Ann Author</creator><title>Merger</title></cp>');
	await change(
		'_rels/.rels',
		'</Relationships>',
		`<Relationship Id="rIdCore" Type="${TYPES}/core" Target="docProps/core.xml"/></Relationships>`,
	);
	await change(
		'[Content_Types].xml',
		'</Types>',
		'<Override PartName="/docProps/core.xml" ContentType="application/xml"/></Types>',
	);
};

const inPart = async (book: JSZip, name: string, end: string, added: string): Promise<void> => {
	const xml = await book.file(name)!.async('string');
	expect(xml).toContain(end);
	book.file(name, xml.replace(end, `${added}${end}`));
};

describe('packElements', () => {
	it('writes the workbook of a chart once, and nothing about its file', async () => {
		const deck = await open(await chartDeck(withFolder));
		const chart = deck.find('chart');
		const before = JSON.stringify(chart);
		const text = await pack(deck, chart);
		expect(JSON.stringify(chart)).toBe(before);
		const shown = await reveal(text!);
		expect(shown).not.toMatch(SECRET);
		expect(shown).not.toContain('embeddedWorkbookData');
		expect(shown).not.toContain('docProps');
		expect(shown.match(/part\d+\.xlsx"/gu)?.length).toBeGreaterThan(0);
		const { elements } = JSON.parse(text!) as { elements: PptxElement[] };
		const parts = [...readCarried(elements[0]!.carriedParts)!.parts.values()];
		expect(parts.filter(({ part }) => part.endsWith('.xlsx'))).toHaveLength(1);
		expect(parts.every(({ part }) => /^carried\/[0-9a-f]+\/part\d+\.\w+$/u.test(part))).toBe(true);
	});

	it.each<[string, (book: JSZip) => void]>([
		['another file', (book) => void book.file('xl/externalLinks/externalLink1.xml', '<a/>')],
		['a data connection', (book) => void book.file('xl/connections.xml', '<connections/>')],
		['a place on a device', (book) => void book.file('xl/x.xml', '<a b="C:&#92;Users&#92;ann"/>')],
		[
			'a printer',
			(book) => void book.file('xl/p.bin', Buffer.from('\\\\srv01\\print\\x1', 'utf16le')),
		],
	])('gives nothing for a chart whose workbook names %s', async (_name, edit) => {
		const deck = await open(await chartDeck(edit));
		expect(await pack(deck, deck.find('chart'))).toBeUndefined();
	});

	it('gives nothing for a chart whose workbook links to a document', async () => {
		const link = `<Relationship Id="rIdL" Type="${TYPES}/hyperlink" Target="Merger%20plan.docx" TargetMode="External"/>`;
		const rels = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${link}</Relationships>`;
		const deck = await open(
			await chartDeck((book) => void book.file('xl/worksheets/_rels/sheet9.xml.rels', rels)),
		);
		expect(await pack(deck, deck.find('chart'))).toBeUndefined();
	});

	it('gives nothing for a chart whose formulas name another workbook', async () => {
		const zip = await JSZip.loadAsync(fixture(CHARTS));
		for (const name of Object.keys(zip.files))
			if (/charts\/chart\d+\.xml$/u.test(name)) {
				const xml = await zip.file(name)!.async('string');
				zip.file(name, xml.replaceAll('<c:f>', '<c:f>[Merger.xlsx]'));
			}
		const deck = await open(await zip.generateAsync({ type: 'uint8array' }));
		expect(await pack(deck, deck.find('chart'))).toBeUndefined();
	});

	it('takes out of a workbook what a document library and its people left in it', async () => {
		const bytes = await chartDeck(async (book) => {
			book.file('customXml/item1.xml', '<p><Url>https://contoso.test/Merger</Url></p>');
			await inPart(
				book,
				'xl/_rels/workbook.xml.rels',
				'</Relationships>',
				`<Relationship Id="rIdC" Type="${TYPES}/customXml" Target="../customXml/item1.xml"/>`,
			);
			await inPart(book, 'xl/workbook.xml', '<sheets>', '<fileSharing userName="Ann Author"/>');
			book.file(
				'xl/persons/person.xml',
				'<personList><person displayName="Ann" id="{1}" userId="S::ann@contoso.test::1" providerId="AD"/></personList>',
			);
			book.file(
				'xl/pivotCache/pivotCacheDefinition1.xml',
				'<pivotCacheDefinition refreshedBy="Ann Author" refreshedVersion="8"/>',
			);
		});
		const deck = await open(bytes);
		const shown = await reveal((await pack(deck, deck.find('chart')))!);
		expect(shown).not.toMatch(SECRET);
		expect(shown).not.toMatch(/contoso|customXml/u);
		expect(shown).toContain('displayName="Ann"');
		expect(shown).toContain('refreshedVersion="8"');
	});

	it('takes only the first picture of a photo that has more after its end', async () => {
		const deck = await open(fixture(CHARTS));
		const profile = Buffer.concat([
			Buffer.from([0xff, 0xe2, 0, 16]),
			Buffer.from('ICC_PROFILE\0\x01\x01'),
		]);
		// Two scans, as a progressive photo has, with a stuffed byte and a restart in the first.
		const scans = Buffer.from('ffda000201ff00ffd002ffc4000300ffda000203ffd9', 'hex');
		const list = Buffer.concat([Buffer.from([0xff, 0xe2, 0, 12]), Buffer.from('MPF\0Merger')]);
		const start = Buffer.from('ffd8', 'hex');
		const photo = Buffer.concat([start, profile, list, scans]);
		const second = Buffer.concat([start, Buffer.from([0xff, 0xfe, 0, 8]), Buffer.from('Merger')]);
		const imageData = `data:image/jpeg;base64,${Buffer.concat([photo, second]).toString('base64')}`;
		const box = { x: 0, y: 0, width: 9, height: 9 };
		const text = await pack(deck, { id: 'p', type: 'picture', ...box, imageData } as PptxElement);
		const [, data] = /base64,([^"]+)/u.exec(text!)!;
		expect(Buffer.from(data!, 'base64')).toStrictEqual(Buffer.concat([start, profile, scans]));
	});

	it('takes from a picture what its file says besides the picture', async () => {
		const deck = await open(fixture(CHARTS));
		const pixel = Buffer.from(
			'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
			'base64',
		);
		const note = Buffer.from('Title\0Merger plan');
		const length = Buffer.alloc(4);
		length.writeUInt32BE(note.length);
		const png = Buffer.concat([
			pixel.subarray(0, 33),
			length,
			Buffer.from('tEXt'),
			note,
			Buffer.alloc(4),
			pixel.subarray(33),
			Buffer.from('Merger'),
		]);
		const exif = Buffer.from(
			'ffe1002a457869660000 4d4d002a00000008 0002 010d000200000007 0000002e 0112000300000001 00060000'.replaceAll(
				' ',
				'',
			),
			'hex',
		);
		const jpeg = Buffer.concat([
			Buffer.from('ffd8ffe000104a46494600010100000100010000', 'hex'),
			exif,
			Buffer.from([0xff, 0xfe, 0, 8]),
			Buffer.from('Merger'),
			Buffer.from('ffda00020102ffd9', 'hex'),
		]);
		const picture = (type: string, bytes: Buffer) =>
			({
				id: 'p',
				type: 'picture',
				x: 0,
				y: 0,
				width: 9,
				height: 9,
				imageData: `data:${type};base64,${bytes.toString('base64')}`,
			}) as PptxElement;
		const bytesIn = async (type: string, bytes: Buffer) => {
			const text = await pack(deck, picture(type, bytes));
			const [url] = /data:[^"]+/u.exec(text ?? '') ?? [];
			return url && Buffer.from(url.split(',')[1]!, 'base64');
		};
		expect(await bytesIn('image/png', png)).toStrictEqual(pixel);
		const plain = await bytesIn('image/jpeg', jpeg);
		expect(plain?.toString('latin1')).not.toContain('Merger');
		// The photo is still shown the right way up.
		expect(plain?.toString('hex')).toContain('011200030000000100060000');
		// A kind that is not looked into, and a drawing with the name of its document.
		expect(await bytesIn('image/gif', Buffer.from('GIF89a'))).toBeUndefined();
		const svg = '<svg sodipodi:docname="Merger.svg"/>';
		expect(await bytesIn('image/svg+xml', Buffer.from(svg))).toBeUndefined();
	});

	it.each<[string, Record<string, unknown>]>([
		['a folder in its description', { altText: 'C:\\Users\\ann\\logo.png' }],
		['a folder in its markup', { rawXml: { 'p:cNvPr': { '@_descr': '/Users/ann/logo.png' } } }],
		['a link to a file', { actionClick: { url: 'file:///srv/plan.docx' } }],
		['an encoded folder', { actionClick: { url: 'https://a.test/?f=C%3A%5CUsers%5Cann' } }],
		['a link to a document next to it', { actionClick: { url: 'Merger%20plan.docx' } }],
		['a link of another program', { actionClick: { url: 'onenote:plan' } }],
		['an object of another program', { type: 'ole' }],
		[
			'a clip',
			{ type: 'group', children: [{ id: 'c', type: 'media', x: 0, y: 0, width: 1, height: 1 }] },
		],
	])('gives nothing for an element with %s', async (_name, fields) => {
		const deck = await open(fixture(CHARTS));
		const element = { id: 'a', type: 'shape', x: 0, y: 0, width: 9, height: 9, ...fields };
		expect(await pack(deck, element as unknown as PptxElement)).toBeUndefined();
	});

	it('looks through a long text that only starts like a picture in time', async () => {
		const deck = await open(fixture(CHARTS));
		const box = { id: 'a', type: 'text', x: 0, y: 0, width: 9, height: 9 };
		const start = performance.now();
		await pack(deck, { ...box, text: `data:${'a'.repeat(400_000)}` } as PptxElement);
		expect(performance.now() - start).toBeLessThan(5000);
	});

	it('says which table loses its style', async () => {
		const deck = await open(fixture('e2e/table-styling.pptx'));
		const table = deck.slides
			.flatMap(({ elements }) => elements)
			.find(({ type }) => type === 'table')!;
		const id = '{C0FFEE00-1111-2222-3333-444455556666}';
		const own = {
			...table,
			tableData: { ...(table as { tableData?: object }).tableData, tableStyleId: id },
		} as PptxElement;
		const source = {
			...deck.handler.copySource()!,
			tableStyles: { [id]: { styleId: id } as never },
		};
		const text = await packElements([own], source);
		expect(readTransferredElements(text!)?.leftOut).toStrictEqual(['tableStyle']);
	});
});

const element = (fields: Record<string, unknown> = {}) => ({
	id: 'one',
	type: 'shape',
	shapeType: 'rect',
	x: 0,
	y: 0,
	width: 100,
	height: 50,
	...fields,
});
const read = (...elements: unknown[]) =>
	readTransferredElements(JSON.stringify({ v: 1, elements, leftOut: [] }));
const PNG = 'data:image/png;base64,iVBORw0KGgo=';

describe('readTransferredElements', () => {
	it('takes plain shapes as they are', () => {
		const layout = { layoutTarget: 'inner' };
		const text = 'Look at ppt/media/image1.png';
		const shape = element({ text, pathData: 'M 0.5 0 L 10 10 Z', layout });
		expect(read(shape)).toMatchObject({ elements: [shape], leftOut: [] });
	});

	const deep = (levels: number) => `${'{"a":'.repeat(levels)}1${'}'.repeat(levels)}`;
	it.each<[string, string]>([
		['nothing', ''],
		['no JSON', 'elements'],
		['a list', '[]'],
		['another version', JSON.stringify({ v: 2, elements: [element()] })],
		['no elements', JSON.stringify({ v: 1, elements: [] })],
		['a text for an element', JSON.stringify({ v: 1, elements: ['text'] })],
		['an unknown kind', JSON.stringify({ v: 1, elements: [element({ type: 'ole' })] })],
		['a size that is no number', JSON.stringify({ v: 1, elements: [element({ width: '9' })] })],
		['a group without a list', JSON.stringify({ v: 1, elements: [element({ type: 'group' })] })],
		[
			'too many in a group',
			JSON.stringify({
				v: 1,
				elements: [
					element({
						type: 'group',
						children: Array.from({ length: MAX_TRANSFER_ELEMENTS }, () => element()),
					}),
				],
			}),
		],
		[
			'a value too deep',
			`{"v":1,"elements":[${JSON.stringify(element()).slice(0, -1)},"b":${deep(5000)}}]}`,
		],
		['too much', ' '.repeat(MAX_TRANSFER_LENGTH + 1)],
	])('refuses %s', (_name, text) => {
		expect(readTransferredElements(text)).toBeUndefined();
	});

	it.each([
		'ppt/media/image1.png',
		'../media/image1.png',
		'https://example.test/a.png',
		'file:///C:/a.png',
		'\\\\host.test\\share\\a.png',
		'carried/../ppt/media/image1.png',
	])('takes the name %s of a picture off, and keeps the picture that came along', (name) => {
		const found = read(
			element({
				type: 'picture',
				imageData: PNG,
				imagePath: name,
				svgPath: name,
				shapeStyle: { fillMode: 'image', fillImageUrl: name },
			}),
		);
		expect(found?.leftOut).toStrictEqual(['part']);
		expect(found?.elements[0]).toMatchObject({ imageData: PNG });
		expect(JSON.stringify(found?.elements)).not.toContain(name.replaceAll('\\', '\\\\'));
	});

	it('takes off actions, and keeps a web link', () => {
		const found = read(
			element({ actionClick: { action: 'ppaction://program', url: 'C:\\Tools\\tool.exe' } }),
			element({ id: 'two', actionClick: { url: 'https://example.test/' } }),
		);
		expect(found?.leftOut).toStrictEqual(['part']);
		expect(JSON.stringify(found?.elements[0])).not.toContain('tool.exe');
		expect(found?.elements[1]?.actionClick).toMatchObject({ url: 'https://example.test/' });
	});

	it('looks up no id in the open file', () => {
		const rawXml = { 'p:spPr': { 'a:blipFill': { 'a:blip': { '@_r:embed': 'rId2' } } } };
		const source = 'ppt/slides/slide1.xml';
		const found = read(
			element({ rawXml, relationshipSourcePath: source }),
			element({ id: 'two', relationshipSourcePath: source }),
			element({
				id: 'three',
				type: 'group',
				children: [element({ id: 'four', rawXml, relationshipSourcePath: 'carried/a/../../x' })],
			}),
		)!;
		const [first, second, group] = found.elements;
		expect(first?.relationshipSourcePath).toBe('carried/none/source.xml');
		expect(second?.relationshipSourcePath).toBeUndefined();
		expect(group).toMatchObject({
			children: [{ relationshipSourcePath: 'carried/none/source.xml' }],
		});
	});

	it('keeps of carried parts only known kinds, web links and actions of the show', () => {
		const xml = (body: string) => Buffer.from(body).toString('base64');
		const chart = (action: string) =>
			`<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:hlinkClick action="${action}"/></c:chartSpace>`;
		const link = (id: string, type: string, target: string) => ({
			id,
			type: `${TYPES}/${type}`,
			target,
		});
		const text = writeCarried(
			{
				v: 1,
				relations: [
					{ id: 'rId5', type: `${TYPES}/chart`, part: 'carried/a/chart.xml' },
					{ id: 'rId6', type: `${TYPES}/oleObject`, part: 'carried/a/tool.bin' },
					{ id: 'rId7', type: `${TYPES}/image`, part: 'carried/a/../../ppt/media/image1.png' },
				],
				links: [
					link('rId1', 'hyperlink', 'https://example.test/'),
					link('rId2', 'hyperlink', 'file:///C:/tool.exe'),
					link('rId3', 'image', 'https://example.test/a.png'),
					link('rId4', 'oleObject', 'file:///C:/a.xlsx'),
				],
			},
			[
				{
					part: 'carried/a/chart.xml',
					type: `${TYPES}/chart`,
					data: xml(chart('ppaction://program')),
				},
				{ part: 'carried/a/tool.bin', type: `${TYPES}/oleObject`, data: 'AAAA' },
			],
		);
		const found = read(
			element({ carriedParts: text, relationshipSourcePath: 'carried/a/source.xml' }),
		);
		expect(found?.leftOut).toStrictEqual(['part']);
		const { header, parts } = readCarried(found!.elements[0]!.carriedParts)!;
		expect(header.links.map(({ id }) => id)).toStrictEqual(['rId1']);
		expect(header.relations.map(({ id }) => id)).toStrictEqual(['rId5']);
		expect([...parts.keys()]).toStrictEqual(['carried/a/chart.xml']);
		const data = Buffer.from([...parts.values()][0]!.data!, 'base64').toString();
		expect(data).not.toContain('hlinkClick');
		expect(readCarriedHeader(read(element({ carriedParts: 7 }))?.elements[0]?.carriedParts)).toBe(
			undefined,
		);
	});
});

it('saves in another file what another window copied: chart, workbook and link', async () => {
	const from = await open(await chartDeck(withFolder));
	const chart = from.find('chart');
	const text = await pack(from, chart);
	const { elements, source, leftOut } = readTransferredElements(text!)!;
	expect(leftOut).toStrictEqual([]);

	const to = await open(fixture('e2e/format-painter.pptx'));
	expect(to.handler.ownsCopySource(source)).toBe(false);
	const adopted = await to.handler.adoptElements(elements, source);
	expect(adopted.leftOut).toStrictEqual([]);
	const slide = to.slides[0]!;
	slide.elements.push(...adopted.elements);
	const zip = await JSZip.loadAsync(await to.handler.save(to.slides));
	const targetsOf = async (part: string) =>
		[
			...parseRelationships(await zip.file(relationshipsPartFor(part))!.async('string')).values(),
		].map(({ target }) => resolvePartPath(part, target));
	const part = (await targetsOf(slide.id)).find((name) => name.includes('/charts/'))!;
	const book = (await targetsOf(part)).find((name) => name.endsWith('.xlsx'))!;
	const workbook = await JSZip.loadAsync(await zip.file(book)!.async('uint8array'));
	expect(await workbook.file('xl/workbook.xml')!.async('string')).not.toContain('absPath');
	expect(Object.keys(workbook.files).some((name) => name.startsWith('xl/worksheets/'))).toBe(true);
	const again = await open(await zip.generateAsync({ type: 'uint8array' }));
	const series = (one: PptxElement) => (one.type === 'chart' ? one.chartData?.series : undefined);
	expect(series(again.find('chart'))?.map(({ values }) => values)).toStrictEqual(
		series(chart)?.map(({ values }) => values),
	);
});
