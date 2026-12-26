/**
 * What Apply to all in the Format pane writes into the file: the size of a group with its members,
 * the height of a table with its rows, and one loaded picture as the fill of several shapes.
 */
import { readFileSync } from 'node:fs';
import path from 'node:path';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import type { GroupPptxElement, PptxElement, TablePptxElement } from '../../core/types';
import { replacePicturePatch } from '../../core/utils/picture-edits';
import { elementSizePatch } from '../../editor/render/element-size';
import { PptxHandler } from '../../index';
import { requireFixture } from '../require-fixture';

const BASE_DECK = path.resolve(__dirname, '../fixtures/e2e/linked-textbox.pptx');
const PNG =
	'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
const NS =
	'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
	'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
	'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const IMAGE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';

type Four = readonly [number, number, number, number];
const frame = ([x, y, cx, cy]: Four) => `<a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/>`;
const shape = (id: number, name: string, at: Four, fill = '<a:noFill/>') =>
	`<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm>${frame(at)}</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${fill}</p:spPr></p:sp>`;
const picture = (id: string) =>
	`<a:blipFill><a:blip r:embed="${id}"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>`;
const group = (id: number, name: string, at: Four, [x, y, cx, cy]: Four, members: string) =>
	`<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm>${frame(at)}<a:chOff x="${x}" y="${y}"/><a:chExt cx="${cx}" cy="${cy}"/></a:xfrm></p:grpSpPr>${members}</p:grpSp>`;
const row = (height: number) =>
	`<a:tr h="${height}"><a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:t>x</a:t></a:r></a:p></a:txBody></a:tc></a:tr>`;
const table = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="60" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm>${frame([0, 0, 1905000, 952500])}</p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="1905000"/></a:tblGrid>${row(381000)}${row(571500)}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;

/** Groups at half scale, one in the other; a table; two shapes with a picture and one without. */
async function load(preferDataUrls = false) {
	const zip = await JSZip.loadAsync(readFileSync(requireFixture(BASE_DECK)));
	const dot = shape(42, 'Dot', [190500, 190500, 381000, 381000]);
	const inner = group(41, 'Inner', [571500, 952500, 762000, 381000], [0, 0, 1524000, 762000], dot);
	const body =
		group(
			40,
			'Outer',
			[952500, 952500, 2857500, 1524000],
			[190500, 285750, 5715000, 3048000],
			inner,
		) +
		table +
		shape(70, 'First', [0, 0, 952500, 952500], picture('rId90')) +
		shape(71, 'Second', [0, 0, 952500, 952500], picture('rId91')) +
		shape(72, 'Plain', [0, 0, 952500, 952500]);
	zip.file(
		'ppt/slides/slide1.xml',
		`<p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${body}</p:spTree></p:cSld></p:sld>`,
	);
	const rels = 'ppt/slides/_rels/slide1.xml.rels';
	const types = '[Content_Types].xml';
	zip.file(
		rels,
		(await zip.file(rels)!.async('string')).replace(
			'</Relationships>',
			`<Relationship Id="rId90" Type="${IMAGE}" Target="../media/one.png"/><Relationship Id="rId91" Type="${IMAGE}" Target="../media/two.png"/></Relationships>`,
		),
	);
	const typesXml = await zip.file(types)!.async('string');
	if (!typesXml.includes('Extension="png"'))
		zip.file(
			types,
			typesXml.replace('<Default', '<Default Extension="png" ContentType="image/png"/><Default'),
		);
	const bytes = Buffer.from(PNG, 'base64');
	zip.file('ppt/media/one.png', bytes);
	zip.file('ppt/media/two.png', Buffer.concat([bytes, Buffer.from([0])]));
	const handler = new PptxHandler();
	const data = await handler.load(await zip.generateAsync({ type: 'arraybuffer' }), {
		preferDataUrls,
	});
	return { handler, data };
}

type Loaded = Awaited<ReturnType<typeof load>>;
const named = <T extends PptxElement>({ data }: Pick<Loaded, 'data'>, name: string) =>
	data.slides[0]!.elements.find((element) => element.name === name) as T;

async function edit(deck: Loaded, name: string, patch: (element: PptxElement) => object) {
	const slide = deck.data.slides[0]!;
	slide.elements = slide.elements.map((element) =>
		element.name === name ? ({ ...element, ...patch(element) } as PptxElement) : element,
	);
	slide.isDirty = true;
	const zip = await JSZip.loadAsync(await deck.handler.save(deck.data.slides));
	const xml = await zip.file('ppt/slides/slide1.xml')!.async('string');
	const rels = await zip.file('ppt/slides/_rels/slide1.xml.rels')!.async('string');
	const data = await new PptxHandler().load(await zip.generateAsync({ type: 'arraybuffer' }));
	/** The part that fills the shape. */
	const filledWith = (shapeName: string) => {
		const own = xml.slice(xml.indexOf(`name="${shapeName}"`)).split('</p:sp>')[0]!;
		const id = /<a:blip[^>]*r:embed="([^"]+)"/u.exec(own)?.[1];
		return new RegExp(`<Relationship [^>]*Id="${id}"[^>]*>`, 'u')
			.exec(rels)?.[0]
			.match(/Target="([^"]+)"/u)?.[1];
	};
	return { data, xml, filledWith };
}

describe('the size of a group and a table in the file', () => {
	it('scales the members once, also those of a group in it', async () => {
		const deck = await load();
		const before = named<GroupPptxElement>(deck, 'Outer');
		const patch = elementSizePatch(before, { width: before.width * 2 }) as GroupPptxElement;
		const saved = await edit(deck, 'Outer', () => patch);
		const outer = named<GroupPptxElement>(saved, 'Outer');
		const inner = outer.children[0] as GroupPptxElement;
		expect(outer).toMatchObject({ x: before.x, y: before.y, width: 600, height: 160 });
		expect(inner).toMatchObject({ x: 40, y: 35, width: 80, height: 20 });
		expect(inner.children[0]).toMatchObject({ x: 10, y: 5, width: 20, height: 10 });
		// The file keeps the members in their own units, as PowerPoint does.
		expect(saved.xml).toContain('<a:chExt cx="5715000" cy="3048000"');
		expect(saved.xml).toMatch(
			/<a:off x="190500" y="190500".{0,10}><a:ext cx="381000" cy="381000"/u,
		);
		// What the editor shows is what the file has.
		const shown = patch.children[0] as GroupPptxElement;
		expect(shown.x).toBeCloseTo(inner.x);
		expect(shown.children[0]!.width).toBeCloseTo(inner.children[0]!.width);
	});

	it('gives the rows their share of a new height', async () => {
		const saved = await edit(await load(), 'Table', (element) =>
			elementSizePatch(element, { height: 200 }),
		);
		expect(saved.xml).toContain('<a:tr h="762000"');
		expect(saved.xml).toContain('<a:tr h="1143000"');
		expect(named<TablePptxElement>(saved, 'Table').height).toBe(200);
	});
});

describe('one loaded picture as the fill of several shapes', () => {
	it.each(['data', 'blob'])('shares one part from a %s URL', async (kind) => {
		const deck = await load(kind === 'data');
		const url = (await deck.handler.getImageData('ppt/media/one.png'))!;
		expect(url.startsWith(`${kind}:`)).toBe(true);
		await edit(deck, 'Second', () => replacePicturePatch(url));
		const saved = await edit(deck, 'Plain', (element) => ({
			shapeStyle: {
				...(element as { shapeStyle?: object }).shapeStyle,
				fillMode: 'image',
				fillImageUrl: url,
				fillImageMode: 'stretch',
			},
		}));
		const part = saved.filledWith('Plain');
		expect(saved.filledWith('Second')).toBe(part);
		expect(saved.filledWith('First')).toBe('../media/one.png');
		// Its bytes alone do not name the part, so they are written once for both.
		if (kind === 'blob') expect(part).toBe('../media/one.png');
	});
});
