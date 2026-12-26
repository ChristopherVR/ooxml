/**
 * Decks in which several objects share one `p:cNvPr/@id`, as other programs write them. A nested
 * group with the id of the group around it was read with the outer group's list of children, so its
 * own were lost. What names a shared id must also find the object PowerPoint finds: the expected
 * targets were read from PowerPoint 16 through its object model.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PresentationBuilder } from '../../core/builders/sdk/PresentationBuilder';
import { PptxHandler } from '../../core/PptxHandler';
import type { PptxElement, PptxSlide } from '../../core/types';

const SLIDE = 'ppt/slides/slide1.xml';
const frame = (tag: string) =>
	`<${tag}><a:off x="914400" y="914400"/><a:ext cx="914400" cy="914400"/>`;
const shape = (id: number, name: string) =>
	`<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${frame('a:xfrm')}</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${name}</a:t></a:r></a:p></p:txBody></p:sp>`;
const group = (id: number, name: string, ...children: string[]) =>
	`<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>${frame('a:xfrm')}<a:chOff x="914400" y="914400"/><a:chExt cx="914400" cy="914400"/></a:xfrm></p:grpSpPr>${children.join('')}</p:grpSp>`;
const line = (id: number, name: string, from: number, to: number) =>
	`<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvCxnSpPr><a:stCxn id="${from}" idx="3"/><a:endCxn id="${to}" idx="1"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr>${frame('a:xfrm')}</a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom></p:spPr></p:cxnSp>`;
const either = (choice: string, fallback: string) =>
	`<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><mc:Choice Requires="a14">${choice}</mc:Choice><mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`;
/** Appear, on click, for the object `id`. */
const appear = (id: number) =>
	`<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst><p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="4" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="5" presetID="1" presetClass="entr" presetSubtype="0" fill="hold" nodeType="clickEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:set><p:cBhvr><p:cTn id="6" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="${id}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>`;

const buffer = (bytes: Uint8Array) =>
	bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;

async function deck(shapes: string, timing = ''): Promise<ArrayBuffer> {
	const { handler, data } = await PresentationBuilder.create({ initialSlideCount: 1 });
	const zip = await JSZip.loadAsync(await handler.save(data.slides));
	const xml = await zip.file(SLIDE)!.async('string');
	zip.file(
		SLIDE,
		xml.replace('</p:spTree>', `${shapes}</p:spTree>`).replace('</p:sld>', `${timing}</p:sld>`),
	);
	return buffer(await zip.generateAsync({ type: 'uint8array' }));
}

interface Seen {
	/** `name`, or `name(children)` for a group. */
	tree: string;
	/** Name of the object with each id. */
	byId: Map<string, string>;
	slide: PptxSlide;
}

async function open(
	bytes: ArrayBuffer,
): Promise<Seen & { handler: PptxHandler; slides: PptxSlide[] }> {
	const handler = new PptxHandler();
	const { slides } = await handler.load(bytes);
	const byId = new Map<string, string>();
	const describeAll = (elements: readonly PptxElement[]): string =>
		elements
			.map((element) => {
				byId.set(String(element.shapeId), element.name ?? '');
				return element.type === 'group'
					? `${element.name}(${describeAll(element.children)})`
					: element.name;
			})
			.join(' ');
	return { handler, slides, slide: slides[0]!, tree: describeAll(slides[0]!.elements), byId };
}

/** The deck as loaded, saved unedited and opened, and edited, saved and opened. */
async function rounds(bytes: ArrayBuffer): Promise<{ xml: string; seen: Seen }[]> {
	const results: { xml: string; seen: Seen }[] = [];
	for (const edit of [undefined, false, true]) {
		const loaded = await open(bytes);
		if (edit) {
			loaded.slide.elements[0]!.x += 5;
			loaded.slide.isDirty = true;
		}
		const saved = edit === undefined ? bytes : buffer(await loaded.handler.save(loaded.slides));
		const xml = await (await JSZip.loadAsync(saved)).file(SLIDE)!.async('string');
		results.push({ xml, seen: await open(saved) });
	}
	return results;
}

const target = (xml: string) => /<p:spTgt spid="(\d+)"/u.exec(xml)?.[1] ?? '';
const ends = (xml: string) =>
	[/<a:stCxn[^>]* id="(\d+)"/u, /<a:endCxn[^>]* id="(\d+)"/u].map(
		(end) => end.exec(xml)?.[1] ?? '',
	);

describe('objects that share an id', () => {
	it('keeps the contents of nested groups with one id', async () => {
		const bytes = await deck(
			group(5, 'outer', shape(6, 'a'), group(5, 'middle', group(5, 'inner', shape(7, 'deep')))),
		);
		for (const { seen } of await rounds(bytes)) {
			expect(seen.tree).toBe('outer(a middle(inner(deep)))');
			expect(seen.byId.size).toBe(5);
		}
	});

	it('keeps the contents of sibling groups with one id and different children', async () => {
		const bytes = await deck(
			group(5, 'one', shape(6, 'a')) + group(5, 'two', shape(7, 'b'), shape(6, 'c'), shape(8, 'd')),
		);
		for (const { seen } of await rounds(bytes)) {
			expect(seen.tree).toBe('one(a) two(b c d)');
			expect(seen.byId.size).toBe(6);
		}
	});

	it.each([
		['the first of three shapes', shape(5, 'A') + shape(5, 'B') + shape(5, 'C'), 5, 'A'],
		['a group before one inside it', group(5, 'out', shape(6, 'A'), group(5, 'in')), 5, 'out'],
		[
			'the last group before earlier ones',
			group(5, 'g1', shape(6, 'A')) + group(7, 'g2', shape(6, 'B')),
			6,
			'B',
		],
		[
			'a shape on the slide before one in a group',
			group(7, 'g', shape(6, 'A')) + shape(6, 'B'),
			6,
			'B',
		],
	])('animates %s', async (_, shapes, id, expected) => {
		for (const { xml, seen } of await rounds(await deck(shapes, appear(id)))) {
			expect(target(xml)).toBe(String(id));
			expect(seen.byId.get(String(id))).toBe(expected);
		}
	});

	it('leaves the ends of a connector on the objects that keep their ids', async () => {
		const bytes = await deck(
			group(5, 'g1', shape(6, 'A')) + group(5, 'g2', shape(6, 'B')) + line(9, 'line', 6, 5),
		);
		for (const { xml, seen } of await rounds(bytes)) {
			expect(ends(xml)).toStrictEqual(['6', '5']);
			expect(ends(xml).map((id) => seen.byId.get(id))).toStrictEqual(['B', 'g1']);
		}
	});

	it('keeps both branches of an envelope under one id', async () => {
		const bytes = await deck(shape(5, 'plain') + either(shape(5, 'new'), shape(5, 'old')));
		const [, unedited, edited] = await rounds(bytes);
		for (const { xml } of [unedited!, edited!]) {
			const [plain, modern, old] = ['plain', 'new', 'old'].map(
				(name) => new RegExp(`<p:cNvPr id="(\\d+)" name="${name}"`, 'u').exec(xml)?.[1],
			);
			expect(plain).toBe('5');
			expect(modern).not.toBe('5');
			expect(old).toBe(modern);
		}
	});

	it('keeps an enveloped shape between its neighbours', async () => {
		const bytes = await deck(
			shape(2, 'one') + either(shape(3, 'two'), shape(3, 'x')) + shape(4, 'three'),
		);
		const [loaded] = await rounds(bytes);
		expect(loaded!.seen.tree).toBe('one two three');
	});

	it('writes the shape of an envelope inside an envelope once', async () => {
		const inner = either(shape(3, 'nested'), shape(3, 'x'));
		const bytes = await deck(shape(2, 'one') + either(inner + shape(8, 'inner'), shape(3, 'y')));
		for (const { xml, seen } of await rounds(bytes)) {
			expect(xml.match(/name="nested"/gu)).toHaveLength(1);
			expect(seen.tree.split(' ').toSorted()).toStrictEqual(['inner', 'nested', 'one']);
		}
	});

	it('changes no id of a slide whose objects have their own', async () => {
		const bytes = await deck(group(5, 'g', shape(6, 'a'), group(7, 'h', shape(8, 'b'))), appear(8));
		const [loaded, unedited] = await rounds(bytes);
		expect(unedited!.xml).toBe(loaded!.xml);
	});

	it('writes an edit to the object of a notes page it was made on', async () => {
		const first = await PresentationBuilder.create({ initialSlideCount: 1 });
		first.data.slides[0]!.notes = 'Notes';
		const zip = await JSZip.loadAsync(await first.handler.save(first.data.slides));
		const path = Object.keys(zip.files).find((name) => /notesSlides\/[^/]+\.xml$/u.test(name))!;
		const xml = await zip.file(path)!.async('string');
		const boxes = shape(20, 'N1') + shape(20, 'N2');
		zip.file(path, xml.replace('</p:spTree>', `${boxes}</p:spTree>`));

		const { handler, slides, slide } = await open(
			buffer(await zip.generateAsync({ type: 'uint8array' })),
		);
		const places = (from: PptxSlide) =>
			from.notesShapes!.filter(({ name }) => /^N\d$/u.test(name ?? '')).map(({ x }) => x);
		expect(places(slide)).toStrictEqual([96, 96]);
		slide.notesShapes = slide.notesShapes!.map((box) =>
			box.name === 'N2' ? { ...box, x: box.x + 50 } : box,
		);
		const saved = await open(buffer(await handler.save(slides)));
		expect(places(saved.slide)).toStrictEqual([96, 146]);
	});
});
