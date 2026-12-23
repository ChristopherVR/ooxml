/**
 * Elements from the clipboard of the system: any program can have written them. They must not name a
 * part of the open file, lead to a file or picture elsewhere, or carry an action.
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
import { readCarriedHeader, writeCarried } from '../../core/carried/format';
import { PptxHandler } from '../../core/PptxHandler';
import { acceptTransferredElements, MAX_TRANSFERRED_ELEMENTS } from './transferred-elements';

const TYPES = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PNG = 'data:image/png;base64,iVBORw0KGgo=';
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
const accept = (...fields: Record<string, unknown>[]) =>
	acceptTransferredElements(fields.map(element));

describe('acceptTransferredElements', () => {
	it('takes plain shapes as they are', () => {
		const shape = {
			text: 'Look at ppt/media/image1.png',
			shapeType: 'custom',
			pathData: 'M 0 0 L 10 10 Z',
			pathWidth: 10,
			pathHeight: 10,
			shapeStyle: { fillColor: '#ff0000' },
		};
		const accepted = accept(shape);
		expect(accepted?.dropped).toBe(false);
		expect(accepted?.elements).toMatchObject([shape]);
	});

	it.each([
		['nothing', []],
		['no elements', ['text', 4]],
		['an element without a type', [element({ type: undefined })]],
		['a size that is no number', [element({ width: null })]],
		['a member of a group without a place', [element({ type: 'group', children: [{}] })]],
		['too many', Array.from({ length: MAX_TRANSFERRED_ELEMENTS + 1 }, () => element())],
		[
			'too many in a group',
			[
				element({
					type: 'group',
					children: Array.from({ length: MAX_TRANSFERRED_ELEMENTS }, () => element()),
				}),
			],
		],
	])('refuses %s', (_name, values) => {
		expect(acceptTransferredElements(values as unknown[])).toBeUndefined();
	});

	it.each([
		'ppt/media/image1.png',
		'../media/image1.png',
		'https://example.test/a.png',
		'file:///C:/a.png',
		'\\\\host.test\\share\\a.png',
		'carried/../ppt/media/image1.png',
	])('takes the name %s of a picture off, and keeps the picture that came along', (name) => {
		const accepted = accept({
			type: 'picture',
			imageData: PNG,
			imagePath: name,
			svgPath: name,
			shapeStyle: { fillMode: 'image', fillImageUrl: name },
		});
		expect(accepted?.dropped).toBe(true);
		const [picture] = accepted!.elements;
		expect(picture).toMatchObject({ imageData: PNG });
		expect(JSON.stringify(picture)).not.toContain(name.replaceAll('\\', '\\\\'));
	});

	it('takes off actions, and keeps a web link', () => {
		const accepted = accept(
			{ actionClick: { action: 'ppaction://program', url: 'C:\\Tools\\tool.exe' } },
			{ id: 'two', actionClick: { url: 'https://example.test/' } },
		);
		expect(accepted?.dropped).toBe(true);
		const [first, second] = accepted!.elements;
		expect(JSON.stringify(first)).not.toContain('tool.exe');
		expect(second?.actionClick).toMatchObject({ url: 'https://example.test/' });
	});

	it('looks up no id in the open file', () => {
		const rawXml = { 'p:spPr': { 'a:blipFill': { 'a:blip': { '@_r:embed': 'rId2' } } } };
		const accepted = accept(
			{ rawXml, relationshipSourcePath: 'ppt/slides/slide1.xml' },
			{ id: 'two', relationshipSourcePath: 'ppt/slides/slide1.xml' },
			{
				id: 'three',
				type: 'group',
				children: [element({ id: 'four', rawXml, relationshipSourcePath: 'carried/a/../../x' })],
			},
		);
		const [first, second, group] = accepted!.elements;
		expect(first?.relationshipSourcePath).toBe('carried/none/source.xml');
		expect(second?.relationshipSourcePath).toBeUndefined();
		expect(group).toMatchObject({
			children: [{ relationshipSourcePath: 'carried/none/source.xml' }],
		});
	});

	it('keeps of the addresses of carried parts only those of links', () => {
		const text = writeCarried(
			{
				v: 1,
				relations: [],
				links: [
					{ id: 'rId1', type: `${TYPES}/hyperlink`, target: 'https://example.test/' },
					{ id: 'rId2', type: `${TYPES}/hyperlink`, target: 'file:///C:/tool.exe' },
					{ id: 'rId3', type: `${TYPES}/image`, target: 'https://example.test/a.png' },
					{ id: 'rId4', type: `${TYPES}/oleObject`, target: 'file:///C:/a.xlsx' },
				],
			},
			[],
		);
		const accepted = accept({
			carriedParts: text,
			relationshipSourcePath: 'carried/0123456789abcdef/source.xml',
		});
		const [first] = accepted!.elements;
		expect(readCarriedHeader(first?.carriedParts)).toMatchObject({
			foreign: true,
			links: [{ id: 'rId1' }],
		});
		expect(readCarriedHeader(first?.carriedParts)?.links).toHaveLength(1);
		expect(first?.relationshipSourcePath).toBe('carried/0123456789abcdef/source.xml');
	});

	it('keeps the workbook of a chart only when it is among its parts', () => {
		const chart = (targetPath: string) => ({
			type: 'chart',
			chartData: {
				chartType: 'bar',
				categories: ['A'],
				series: [{ name: 'S', values: [1] }],
				chartPartPath: 'carried/a/ppt/charts/chart1.xml',
				externalData: { relId: 'rId1', targetPath },
			},
		});
		const accepted = accept(
			chart('../embeddings/book.xlsx'),
			chart('../../../../ppt/embeddings/book.xlsx'),
			chart('https://example.test/book.xlsx'),
		);
		const books = accepted!.elements.map((entry) =>
			entry.type === 'chart' ? entry.chartData?.externalData?.targetPath : 'none',
		);
		expect(books).toStrictEqual(['../embeddings/book.xlsx', undefined, undefined]);
	});
});

it('saves a chart that only names an id of the open file as a new one', async () => {
	const file = readFileSync(
		path.resolve(__dirname, '../../__tests__/fixtures/e2e/chart-data-fidelity.pptx'),
	);
	const handler = new PptxHandler();
	const { slides } = await handler.load(Uint8Array.from(file).buffer);
	const slide = slides[0]!;
	const chart = slide.elements.find(({ type }) => type === 'chart')!;
	const values = JSON.parse(JSON.stringify([{ ...chart, id: 'mine' }])) as unknown[];
	slide.elements.push(...acceptTransferredElements(values)!.elements);
	const zip = await JSZip.loadAsync(await handler.save(slides));
	const xml = await zip.file(slide.id)!.async('string');
	const rels = parseRelationships(await zip.file(relationshipsPartFor(slide.id))!.async('string'));
	const parts = [...xml.matchAll(/<c:chart [^>]*r:id="([^"]+)"/gu)].map(([, id]) =>
		resolvePartPath(slide.id, rels.get(id!)!.target),
	);
	expect(new Set(parts).size).toBe(2);
	for (const part of parts) expect(zip.file(part)).not.toBeNull();
});
