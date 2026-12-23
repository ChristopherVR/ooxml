/**
 * Elements copied in one file and pasted into another: the saved file has their parts, under names
 * of its own, and never a part of the file that happened to have the same id.
 */
import { readFileSync } from 'node:fs';
import path from 'node:path';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { findSharedOwnedParts } from '../../../opc/part-ownership';
import {
	parseRelationships,
	relationshipsPartFor,
	resolvePartPath,
} from '../../../opc/relationships';
import { duplicateElement } from '../builders/sdk/slide-operations';
import { PptxHandler } from '../PptxHandler';
import type { ChartPptxElement, PptxElement, PptxSlide } from '../types';
import { cloneSlide } from '../utils/clone-utils';

const FIXTURES = path.resolve(__dirname, '../../__tests__/fixtures');
const fixture = (name: string) => new Uint8Array(readFileSync(path.join(FIXTURES, name)));
const CHARTS = 'e2e/chart-data-fidelity.pptx';
const DIAGRAMS = 'corpus/smartart-chart-table-mix.pptx';

async function open(source: string | Uint8Array) {
	const bytes = typeof source === 'string' ? fixture(source) : source;
	const handler = new PptxHandler();
	const { slides } = await handler.load(Uint8Array.from(bytes).buffer);
	return { handler, slides, zip: await JSZip.loadAsync(bytes) };
}
type Deck = Awaited<ReturnType<typeof open>>;

/** What a paste does with `elements` of `from` once `to` is the open file. */
async function paste(
	from: Deck,
	elements: readonly PptxElement[],
	to: Deck,
	slide = to.slides[0]!,
) {
	const source = from.handler.copySource()!;
	expect(from.handler.ownsCopySource(source)).toBe(true);
	expect(to.handler.ownsCopySource(source)).toBe(false);
	const before = JSON.stringify(elements);
	const adopted = await to.handler.adoptElements(elements, source);
	expect(JSON.stringify(elements)).toBe(before);
	slide.elements.push(
		...adopted.elements.map((element, at) => ({ ...duplicateElement(element), id: `paste-${at}` })),
	);
	return adopted;
}

const find = <T extends PptxElement['type']>(slides: readonly PptxSlide[], type: T) => {
	const found = slides.flatMap(({ elements }) => elements).find((element) => element.type === type);
	if (!found) throw new Error(`no ${type}`);
	return found as Extract<PptxElement, { type: T }>;
};

/** The pasted element as the save left it: that can be a copy bound to the slide. */
const pasted = (slide: PptxSlide, at = 0) => slide.elements.find(({ id }) => id === `paste-${at}`)!;

const text = (zip: JSZip, part: string) => zip.file(part)!.async('string');
const base64 = (zip: JSZip, part: string) => zip.file(part)!.async('base64');

async function targets(zip: JSZip, part: string): Promise<Map<string, string>> {
	const rels = parseRelationships(await zip.file(relationshipsPartFor(part))?.async('string'));
	return new Map(
		[...rels.values()]
			.filter(({ mode }) => mode !== 'External')
			.map(({ id, target }) => [id, resolvePartPath(part, target)]),
	);
}

/** Every id in the slides and what they lead to names a relationship, and that a part. */
async function expectWhole(zip: JSZip): Promise<void> {
	const types = await text(zip, '[Content_Types].xml');
	for (const part of Object.keys(zip.files)) {
		if (!/^ppt\/(?:slides|charts|diagrams|drawings)\/[^/]+\.xml$/u.test(part)) continue;
		const xml = await text(zip, part);
		const rels = parseRelationships(await zip.file(relationshipsPartFor(part))?.async('string'));
		for (const [, id] of xml.matchAll(/\sr:[a-z]+="([^"]+)"/giu))
			expect(rels.has(id!), `${part} names ${id}`).toBe(true);
		for (const target of (await targets(zip, part)).values()) {
			expect(zip.file(target), `${part} leads to ${target}`).not.toBeNull();
			const extension = target.slice(target.lastIndexOf('.') + 1);
			expect(
				types.includes(`PartName="/${target}"`) ||
					types.toLowerCase().includes(`extension="${extension.toLowerCase()}"`),
				`${target} has a content type`,
			).toBe(true);
		}
	}
	expect(Object.keys(zip.files).filter((name) => /carried/u.test(name))).toStrictEqual([]);
	expect(await findSharedOwnedParts(zip)).toStrictEqual([]);
}

async function save(deck: Deck, slides = deck.slides): Promise<JSZip> {
	const zip = await JSZip.loadAsync(await deck.handler.save(slides));
	await expectWhole(zip);
	return zip;
}

const chartPart = (element: PptxElement) => (element as ChartPptxElement).chartData!.chartPartPath!;
/** The workbook of the chart in `part`. */
const workbookOf = async (zip: JSZip, part: string) =>
	base64(
		zip,
		[...(await targets(zip, part)).values()].find((name) => name.endsWith('.xlsx'))!,
	);

/** Name of each picture on the first slide, with the bytes of every part its markup names. */
async function pictures(zip: JSZip): Promise<Map<string, string[]>> {
	const slide = 'ppt/slides/slide1.xml';
	const rels = await targets(zip, slide);
	const found = new Map<string, string[]>();
	for (const [pic] of (await text(zip, slide)).matchAll(/<p:pic>.*?<\/p:pic>/gsu)) {
		const name = /<p:cNvPr [^>]*name="([^"]*)"/u.exec(pic)?.[1] ?? '';
		const ids = [...pic.matchAll(/\sr:(?:embed|link)="([^"]+)"/gu)].map(([, id]) => id!);
		found.set(name, await Promise.all(ids.map((id) => base64(zip, rels.get(id)!))));
	}
	return found;
}

const NS =
	'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const RED =
	'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
const GREY =
	'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGMIYGAAAAD0AFHPAznNAAAAAElFTkSuQmCC';
const place = (x: number) =>
	`<a:xfrm><a:off x="${x}" y="914400"/><a:ext cx="914400" cy="914400"/></a:xfrm>`;
const fill = (id: string) =>
	`<a:blipFill><a:blip r:embed="${id}"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>`;
const shapeName = (id: number, link = '') =>
	`<p:cNvPr id="${id}" name="Shape ${id}">${link}</p:cNvPr>`;
/** A filled shape with a web link, a text that leads to a slide, a table and a group of pictures. */
const MIXED_SLIDE =
	`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld ${NS}><p:cSld><p:spTree>` +
	'<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>' +
	`<p:sp><p:nvSpPr>${shapeName(2, '<a:hlinkClick r:id="rId10"/>')}<p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
	`<p:spPr>${place(0)}<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>${fill('rId8')}</p:spPr></p:sp>` +
	`<p:sp><p:nvSpPr>${shapeName(3)}<p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
	`<p:spPr>${place(914400)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>` +
	'<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US">' +
	'<a:hlinkClick r:id="rId11" action="ppaction://hlinksldjump"/></a:rPr><a:t>Next part</a:t></a:r></a:p></p:txBody></p:sp>' +
	`<p:graphicFrame><p:nvGraphicFramePr>${shapeName(4)}<p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>` +
	'<p:xfrm><a:off x="0" y="2743200"/><a:ext cx="2286000" cy="370840"/></p:xfrm>' +
	'<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/>' +
	'<a:tblGrid><a:gridCol w="2286000"/></a:tblGrid><a:tr h="370840"><a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody>' +
	`<a:tcPr>${fill('rId9')}</a:tcPr></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>` +
	`<p:grpSp><p:nvGrpSpPr>${shapeName(5)}<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>` +
	`<p:pic><p:nvPicPr>${shapeName(6)}<p:cNvPicPr/><p:nvPr/></p:nvPicPr>` +
	`${fill('rId8').replaceAll('a:blipFill', 'p:blipFill')}<p:spPr>${place(3657600)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic></p:grpSp>` +
	'</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>';

async function openMixed(): Promise<Deck> {
	const zip = await JSZip.loadAsync(fixture('custom-show-hyperlinks.pptx'));
	const rels = 'ppt/slides/_rels/slide1.xml.rels';
	const entry = (id: string, kind: string, target: string, mode = '') =>
		`<Relationship Id="${id}" Type="${RELATIONSHIPS}/${kind}" Target="${target}"${mode}/>`;
	zip.file('ppt/slides/slide1.xml', MIXED_SLIDE);
	zip.file('ppt/media/red.png', RED, { base64: true });
	zip.file('ppt/media/grey.png', GREY, { base64: true });
	zip.file(
		rels,
		(await text(zip, rels)).replace(
			'</Relationships>',
			`${entry('rId8', 'image', '../media/red.png')}${entry('rId9', 'image', '../media/grey.png')}` +
				`${entry('rId10', 'hyperlink', 'https://example.test/', ' TargetMode="External"')}` +
				`${entry('rId11', 'slide', 'slide2.xml')}</Relationships>`,
		),
	);
	const types = await text(zip, '[Content_Types].xml');
	if (!/Extension="png"/iu.test(types))
		zip.file(
			'[Content_Types].xml',
			types.replace(/(<Types[^>]*>)/u, '$1<Default Extension="png" ContentType="image/png"/>'),
		);
	return open(await zip.generateAsync({ type: 'uint8array' }));
}

describe('elements pasted into another file', () => {
	it('brings the pictures of fills, table cells and groups, and web links', async () => {
		const from = await openMixed();
		const to = await open(CHARTS);
		const { leftOut } = await paste(from, from.slides[0]!.elements, to);
		expect(leftOut).toStrictEqual(['slideLink']);
		const slide = 'ppt/slides/slide1.xml';
		const zip = await save(to);
		const xml = await text(zip, slide);
		const rels = await targets(zip, slide);
		const embedded = [...xml.matchAll(/\sr:embed="([^"]+)"/gu)].map(([, id]) =>
			base64(zip, rels.get(id!)!),
		);
		expect(await Promise.all(embedded)).toStrictEqual([RED, GREY, RED]);
		expect(xml).toContain('Next part');
		expect(xml).not.toContain('hlinksldjump');
		expect(await text(zip, 'ppt/slides/_rels/slide1.xml.rels')).toContain('https://example.test/');
	});

	it('brings a chart with its workbook, unchanged until it is edited', async () => {
		const from = await open(CHARTS);
		const to = await open(DIAGRAMS);
		const chart = find(from.slides, 'chart');
		const { leftOut } = await paste(from, [chart], to);
		expect(leftOut).toStrictEqual([]);
		const zip = await save(to);

		const copy = pasted(to.slides[0]!);
		expect(copy.carriedParts).toBeUndefined();
		const part = chartPart(copy);
		expect(await text(zip, part)).toBe(await text(from.zip, chartPart(chart)));
		expect(await workbookOf(zip, part)).toBe(await workbookOf(from.zip, chartPart(chart)));

		(copy as ChartPptxElement).chartData!.series[0]!.values[0] = 31415926;
		const edited = await save(to);
		expect(await text(edited, chartPart(pasted(to.slides[0]!)))).toContain('31415926');
	});

	it('takes the chart of its own file where the other one has a chart of the same id', async () => {
		const from = await open(CHARTS);
		const changed = await open(CHARTS);
		for (const { elements } of changed.slides)
			for (const element of elements)
				if (element.type === 'chart') element.chartData!.series[0]!.values[0] = 27182818;
		const to = await open(await changed.handler.save(changed.slides));
		const chart = find(from.slides, 'chart');
		const own = find(to.slides, 'chart');
		expect(own.chartData!.chartRelationshipId).toBe(chart.chartData!.chartRelationshipId);
		await paste(from, [chart], to);
		const zip = await save(to);
		expect(await text(zip, chartPart(pasted(to.slides[0]!)))).not.toContain('27182818');
		expect(await text(zip, chartPart(own))).toContain('27182818');
	});

	it('gives every paste of one copy a chart part of its own', async () => {
		const from = await open(CHARTS);
		const to = await open(DIAGRAMS);
		const { elements } = await paste(from, [find(from.slides, 'chart')], to);
		to.slides[0]!.elements.push({ ...structuredClone(elements[0]!), id: 'paste-1' });
		await save(to);
		const [first, second] = [pasted(to.slides[0]!), pasted(to.slides[0]!, 1)];
		expect(chartPart(first)).not.toBe(chartPart(second));
	});

	it('brings the five parts of a diagram', async () => {
		const from = await open(DIAGRAMS);
		const to = await open(CHARTS);
		const diagram = find(from.slides, 'smartArt');
		const { leftOut } = await paste(from, [diagram], to);
		expect(leftOut).toStrictEqual([]);
		const slide = to.slides[0]!;
		const zip = await save(to);
		const copy = pasted(slide);
		if (copy.type !== 'smartArt') throw new Error('no diagram');
		const [mine, theirs] = [
			await targets(zip, slide.id),
			await targets(from.zip, diagram.relationshipSourcePath!),
		];
		// Written anew, a part has no line break after its declaration and a tag for each end.
		const content = async (file: JSZip, part: string) =>
			(await text(file, part))
				.replace(/\?>\s+</, '?><')
				.replaceAll(/<([\w:]+)([^<>]*)><\/\1>/g, '<$1$2/>');
		for (const key of ['layoutRelId', 'styleRelId', 'colorsRelId', 'drawingRelId'] as const)
			expect(await content(zip, mine.get(copy.smartArtData![key]!)!)).toBe(
				await content(from.zip, theirs.get(diagram.smartArtData![key]!)!),
			);
		expect(await text(zip, mine.get(copy.smartArtData!.dataRelId!)!)).toContain(
			`relId="${copy.smartArtData!.drawingRelId}"`,
		);
	});

	it.each(['picture-formats.pptx', 'svg-picture-crop.pptx'])(
		'brings the original file of every picture of %s',
		async (name) => {
			const from = await open(name);
			const to = await open(CHARTS);
			const elements = from.slides[0]!.elements.filter(({ rawXml }) => rawXml?.['p:blipFill']);
			expect(elements.length).toBeGreaterThan(0);
			const { leftOut } = await paste(from, elements, to);
			expect(leftOut).toStrictEqual([]);
			const saved = await pictures(await save(to));
			for (const [picture, files] of await pictures(from.zip))
				expect(saved.get(picture), picture).toStrictEqual(files);
		},
	);

	it('brings a clip and its poster, as one part however often the markup names it', async () => {
		const from = await open('media-start-modes.pptx');
		const to = await open(CHARTS);
		const { leftOut } = await paste(from, [find(from.slides, 'media')], to);
		expect(leftOut).toStrictEqual([]);
		const zip = await save(to);
		expect([...(await pictures(zip)).values()]).toStrictEqual([
			...(await pictures(from.zip)).values(),
		]);
		expect(Object.keys(zip.files).filter((part) => part.endsWith('.mp4'))).toHaveLength(1);
	});

	it('takes off what leads to a place of the other file and says so', async () => {
		const from = await open('custom-show-hyperlinks.pptx');
		const to = await open(CHARTS);
		const { elements } = from.slides[0]!;
		const { leftOut } = await paste(from, elements, to);
		expect(leftOut).toStrictEqual(['slideLink']);
		const xml = await text(await save(to), 'ppt/slides/slide1.xml');
		expect(xml).not.toContain('customshow');
		for (const words of ['Plain text link', 'Table text link']) expect(xml).toContain(words);
	});

	it('leaves out the workbook a file does not have, and keeps the chart', async () => {
		const broken = await JSZip.loadAsync(fixture(CHARTS));
		for (const name of Object.keys(broken.files)) if (name.endsWith('.xlsx')) broken.remove(name);
		const from = await open(await broken.generateAsync({ type: 'uint8array' }));
		const to = await open(DIAGRAMS);
		const { leftOut } = await paste(from, [find(from.slides, 'chart')], to);
		expect(leftOut).toStrictEqual(['part']);
		const zip = await save(to);
		expect(await text(zip, chartPart(pasted(to.slides[0]!)))).toContain('<c:ser>');
	});

	it('leaves an element as it is when its own file was opened again', async () => {
		const from = await open(CHARTS);
		const to = await open(CHARTS);
		const chart = find(from.slides, 'chart');
		const { elements, leftOut } = await paste(from, [chart], to);
		expect(leftOut).toStrictEqual([]);
		expect(elements[0]!.carriedParts).toBeUndefined();
		expect(elements[0]!.relationshipSourcePath).toBe(chart.relationshipSourcePath);
		await save(to);
	});

	it('can be pasted on, into a third file, before and after a save', async () => {
		const from = await open(CHARTS);
		const between = await open(DIAGRAMS);
		const chart = find(from.slides, 'chart');
		await paste(from, [chart], between);
		for (const saved of [false, true]) {
			if (saved) await save(between);
			const to = await open('picture-formats.pptx');
			const { leftOut } = await paste(between, [pasted(between.slides[0]!)], to);
			expect(leftOut).toStrictEqual([]);
			const zip = await save(to);
			expect(await text(zip, chartPart(pasted(to.slides[0]!)))).toBe(
				await text(from.zip, chartPart(chart)),
			);
		}
	});

	it('saves whole again from an undo step taken before the save', async () => {
		const from = await open(CHARTS);
		const to = await open(DIAGRAMS);
		await paste(from, [find(from.slides, 'chart')], to);
		const step = to.slides.map(cloneSlide);
		await save(to);
		const zip = await save(to, step);
		expect(await workbookOf(zip, chartPart(pasted(step[0]!)))).toBe(
			await workbookOf(from.zip, chartPart(find(from.slides, 'chart'))),
		);
		// Undone and saved, the file has no trace of the paste on its slides.
		step[0]!.elements = step[0]!.elements.filter(({ id }) => id !== 'paste-0');
		await save(to, step);
	});

	it.each([
		['an empty address', ''],
		['an address that is too long', `https://example.test/${'a'.repeat(8192)}`],
	])('loses only the link of a chart with %s, not its workbook', async (_name, target) => {
		const zip = await JSZip.loadAsync(fixture(CHARTS));
		const rels = relationshipsPartFor(chartPart(find((await open(CHARTS)).slides, 'chart')));
		const link = `<Relationship Id="rId90" Type="${RELATIONSHIPS}/hyperlink" Target="${target}" TargetMode="External"/>`;
		zip.file(rels, (await text(zip, rels)).replace('</Relationships>', `${link}</Relationships>`));
		const from = await open(await zip.generateAsync({ type: 'uint8array' }));
		const to = await open(DIAGRAMS);
		const chart = find(from.slides, 'chart');
		const { leftOut } = await paste(from, [chart], to);
		expect(leftOut).toStrictEqual(['part']);
		const saved = await save(to);
		const part = chartPart(pasted(to.slides[0]!));
		expect(await text(saved, part)).toBe(await text(from.zip, chartPart(chart)));
		expect(await workbookOf(saved, part)).toBe(await workbookOf(from.zip, chartPart(chart)));
		expect(await text(saved, relationshipsPartFor(part))).not.toContain('hyperlink');
		expect(to.handler.getCompatibilityWarnings().map(({ code }) => code)).not.toContain(
			'SAVE_CARRIED_PART_LEFT_OUT',
		);
	});

	it.each([
		['oleObject1.pdf', []],
		// Not a kind of part that is taken along: the object is made again around the file it holds.
		['oleObject1.exe', ['rebuilt']],
	] as const)('brings the embedded file %s and says nothing else', async (name, reasons) => {
		const zip = await JSZip.loadAsync(fixture('e2e/ole-embed.pptx'));
		const old = 'ppt/embeddings/oleObject1.pdf';
		const part = `ppt/embeddings/${name}`;
		const bytes = await zip.file(old)!.async('uint8array');
		zip.remove(old);
		zip.file(part, bytes);
		for (const rels of Object.keys(zip.files).filter((entry) => entry.endsWith('.rels')))
			zip.file(rels, (await text(zip, rels)).replaceAll('oleObject1.pdf', name));
		const from = await open(await zip.generateAsync({ type: 'uint8array' }));
		const to = await open(CHARTS);
		const { leftOut } = await paste(from, [find(from.slides, 'ole')], to);
		expect(leftOut).toStrictEqual(reasons);
		const saved = await save(to);
		const [embedded] = [...(await targets(saved, 'ppt/slides/slide1.xml')).values()].filter(
			(target) => target.startsWith('ppt/embeddings/'),
		);
		expect(await saved.file(embedded!)!.async('uint8array')).toStrictEqual(bytes);
	});

	it('leaves behind what a shared session has no room for', async () => {
		const from = await open(CHARTS);
		const to = await open(DIAGRAMS);
		const chart = find(from.slides, 'chart');
		const source = from.handler.copySource()!;
		const lengths = async (left?: number, hostStoresFiles?: boolean) => {
			const room = left === undefined ? undefined : { left, hostStoresFiles };
			const { elements, leftOut } = await to.handler.adoptElements([chart, chart], source, room);
			return { sizes: elements.map(({ carriedParts }) => carriedParts?.length ?? 0), leftOut };
		};
		const [length] = (await lengths()).sizes;
		const spare = 1000;
		expect(await lengths(2 * length! + spare)).toStrictEqual({
			sizes: [length, length],
			leftOut: [],
		});
		// Room for one of the two: the other is made again from its numbers.
		expect(await lengths(length! + spare)).toStrictEqual({
			sizes: [length, 0],
			leftOut: ['size', 'rebuilt'],
		});
		// Less than one: the chart part goes first, and what is below it as far as it fits.
		const { sizes } = await lengths(length! - 1);
		expect(sizes[0]).toBeGreaterThan(0);
		expect(sizes[0]! + sizes[1]!).toBeLessThan(length!);
		expect((await lengths(0)).sizes).toStrictEqual([0, 0]);
		// The parts are markup of the slide: they count where the host stores the files, too.
		expect((await lengths(0, true)).sizes).toStrictEqual([0, 0]);
	});

	it('makes a chart again from its numbers when the text of its parts is broken', async () => {
		const to = await open(DIAGRAMS);
		const from = await open(CHARTS);
		await paste(from, [find(from.slides, 'chart')], to);
		const slide = to.slides[0]!;
		const broken = { ...pasted(slide), carriedParts: '{"v":1,"relations":[' };
		slide.elements = slide.elements.map((element) => (element.id === broken.id ? broken : element));
		const zip = await save(to);
		const [chart] = [...(await targets(zip, slide.id)).values()].filter((part) =>
			part.startsWith('ppt/charts/'),
		);
		expect(await text(zip, chart!)).toContain('<c:ser>');
		expect(to.handler.getCompatibilityWarnings().map(({ code }) => code)).toContain(
			'SAVE_CARRIED_PART_LEFT_OUT',
		);
	});
});
