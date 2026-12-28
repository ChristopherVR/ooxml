// @vitest-environment node
import { readFile } from 'node:fs/promises';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../..';
import type { PptxElement } from '../../core/types';
import { deleteSlideInk, hasDeletableInk } from './delete-ink';

const box = { x: 0, y: 0, width: 10, height: 10 };
const ink = (id: string, extra = {}) =>
	({ id, type: 'ink', ...box, inkPaths: ['M 0 0 L 5 5'], ...extra }) as PptxElement;
const shape = (id: string) => ({ id, type: 'shape', shapeType: 'rect', ...box }) as PptxElement;
const group = (id: string, children: PptxElement[], extra = {}) =>
	({ id, type: 'group', ...box, children, ...extra }) as PptxElement;
const part = (id: string, inkStrokes?: unknown[]) =>
	({ id, type: 'contentPart', ...box, inkStrokes }) as PptxElement;

describe('deleteSlideInk', () => {
	it('deletes drawings and ink parts, and keeps everything else as it was', () => {
		const kept = shape('s');
		const other = part('foreign');
		const elements = [ink('i'), kept, part('p', [{ path: 'M 0 0 L 1 1' }]), other];
		const result = deleteSlideInk(elements)!;
		expect(result).toHaveLength(2);
		expect(result[0]).toBe(kept);
		expect(result[1]).toBe(other);
		expect(elements).toHaveLength(4);
	});

	it('reaches into groups and drops the ones it empties', () => {
		const untouched = group('g3', [shape('c')]);
		const result = deleteSlideInk([
			group('g1', [ink('a'), shape('b'), shape('e')]),
			group('g2', [group('g2a', [ink('d')])]),
			untouched,
		])!;
		expect(result.map(({ id }) => id)).toEqual(['g1', 'g3']);
		expect((result[0] as { children: PptxElement[] }).children.map(({ id }) => id)).toEqual([
			'b',
			'e',
		]);
		expect(result[1]).toBe(untouched);
	});

	it('fits the frame of a group to what stays, without moving it', () => {
		// The case measured in PowerPoint: three shapes in a group turned by 30 degrees.
		const at = (id: string, x: number, y: number, size = 50) =>
			({ ...shape(id), x, y, width: size, height: size }) as PptxElement;
		const [fitted] = deleteSlideInk([
			{
				...group('g', [at('a', 0, 0), at('b', 100, 20), { ...ink('i'), x: 300, y: 200 }]),
				x: 100,
				y: 100,
				width: 360,
				height: 260,
				rotation: 30,
			} as PptxElement,
		])! as (PptxElement & { children: PptxElement[] })[];
		expect(fitted!.x).toBeCloseTo(161.567, 2);
		expect(fitted!.y).toBeCloseTo(60.228, 2);
		expect([fitted!.width, fitted!.height, fitted!.rotation]).toEqual([150, 70, 30]);
		expect(fitted!.children.map(({ x, y }) => [x, y])).toEqual([
			[0, 0],
			[100, 20],
		]);
	});

	it('dissolves a group left with one member, which takes its turn', () => {
		const [only] = deleteSlideInk([
			{
				...group('g', [{ ...shape('a'), x: 4, y: 0 }, ink('i')]),
				x: 100,
				y: 50,
				rotation: 90,
			} as PptxElement,
		])!;
		expect(only).toMatchObject({ id: 'a', type: 'shape', rotation: 90 });
		expect([only!.x, only!.y]).toEqual([100, 54]);
	});

	it('leaves the ink of a layout or master alone when a room slide carries it', () => {
		const inherited = [ink('layout-1'), group('master-2', [ink('master-2-1')])];
		expect(hasDeletableInk(inherited)).toBe(false);
		expect(deleteSlideInk([...inherited, ink('own')])).toEqual(inherited);
	});

	it('keeps locked ink, and has nothing to do when that is all', () => {
		const locks = { locks: { noSelect: true } };
		const locked = [ink('i', locks), group('g', [ink('a')], locks)];
		expect(hasDeletableInk(locked)).toBe(false);
		expect(deleteSlideInk(locked)).toBeUndefined();
		expect(deleteSlideInk([...locked, ink('free')])).toEqual(locked);
		expect(deleteSlideInk([])).toBeUndefined();
	});
});

/** An entrance effect of the shape with id 7: the ink of the fixture's first slide. */
const timing = `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst><p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="4" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="5" presetID="1" presetClass="entr" presetSubtype="0" fill="hold" nodeType="clickEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:set><p:cBhvr><p:cTn id="6" dur="1" fill="hold"/><p:tgtEl><p:spTgt spid="7"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>`;
const groupStart =
	'<p:grpSp><p:nvGrpSpPr><p:cNvPr id="20" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="762000" y="508000"/><a:ext cx="6350000" cy="2621000"/><a:chOff x="762000" y="508000"/><a:chExt cx="6350000" cy="2621000"/></a:xfrm></p:grpSpPr>';

it.each(['on the slide', 'in a group'])(
	'takes animated ink %s out of the file with its strokes, and an undo puts it back',
	async (place) => {
		const fixture = new URL('../../__tests__/fixtures/e2e/ink-contentpart.pptx', import.meta.url);
		const source = await JSZip.loadAsync(await readFile(fixture));
		const slide = 'ppt/slides/slide1.xml';
		let xml = await source.file(slide)!.async('string');
		xml = xml.replace('</p:clrMapOvr>', `</p:clrMapOvr>${timing}`);
		if (place === 'in a group') {
			xml = xml
				.replace('</p:grpSpPr><p:sp>', `</p:grpSpPr>${groupStart}<p:sp>`)
				.replace(
					'</mc:AlternateContent></p:spTree>',
					'</mc:AlternateContent></p:grpSp></p:spTree>',
				);
		}
		source.file(slide, xml);
		const handler = new PptxHandler();
		const { slides } = await handler.load(await source.generateAsync({ type: 'arraybuffer' }));
		const save = async (next: typeof slides) => {
			const zip = await JSZip.loadAsync(await handler.save(next));
			const ink = Object.keys(zip.files).filter((name) => name.startsWith('ppt/ink/ink'));
			return { ink, xml: await zip.file(slide)!.async('string'), zip };
		};

		const cleared = await save(
			slides.map((each) => ({
				...each,
				elements: deleteSlideInk(each.elements) ?? each.elements,
			})),
		);
		expect(cleared.ink).toEqual([]);
		expect(cleared.xml).not.toMatch(/contentPart|spid="7"/u);
		// The rectangle that stayed of the group takes its place.
		expect(cleared.xml).not.toContain('<p:grpSp>');
		const types = await cleared.zip.file('[Content_Types].xml')!.async('string');
		expect(types).not.toContain('/ppt/ink/');

		const undone = await save(slides);
		expect(undone.ink).toHaveLength(2);
		expect(undone.xml).toMatch(/contentPart[\s\S]*spid="7"/u);
	},
);

it('keeps members where they were in the file when a group is fitted to what stays', async () => {
	const fixture = new URL('../../__tests__/fixtures/e2e/ink-contentpart.pptx', import.meta.url);
	const source = await JSZip.loadAsync(await readFile(fixture));
	const slide = 'ppt/slides/slide1.xml';
	const rect = (id: number, x: number) =>
		`<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="R${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${x}" y="3000000"/><a:ext cx="500000" cy="500000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:sp>`;
	// A child space twice the size of the group, so that fitting has a scale to keep.
	const start = groupStart.replace(
		'<a:chOff x="762000" y="508000"/><a:chExt cx="6350000" cy="2621000"/>',
		'<a:chOff x="1524000" y="1016000"/><a:chExt cx="12700000" cy="5242000"/>',
	);
	let xml = await source.file(slide)!.async('string');
	xml = xml
		.replace(
			'</p:grpSpPr><p:sp>',
			`</p:grpSpPr>${start}${rect(30, 2000000)}${rect(31, 4000000)}<p:sp>`,
		)
		.replace('</mc:AlternateContent></p:spTree>', '</mc:AlternateContent></p:grpSp></p:spTree>');
	source.file(slide, xml);
	const handler = new PptxHandler();
	const { slides } = await handler.load(await source.generateAsync({ type: 'arraybuffer' }));
	const onSlide = (elements: PptxElement[]) =>
		elements.flatMap((element) =>
			element.type === 'group'
				? element.children.map((child) => [
						Math.round(element.x + child.x),
						Math.round(element.y + child.y),
						Math.round(child.width),
					])
				: [],
		);
	const before = onSlide(slides[0]!.elements);
	const after = deleteSlideInk(slides[0]!.elements)!;
	// The ink was the last member of the group; the three rectangles stay (to the rounding of px).
	const close = (found: number[][]) => {
		expect(found).toHaveLength(3);
		found
			.flat()
			.forEach((value, at) => expect(Math.abs(value - before.flat()[at]!)).toBeLessThan(2));
	};
	close(onSlide(after));

	const saved = await handler.save([{ ...slides[0]!, elements: after }]);
	const written = await (await JSZip.loadAsync(saved)).file(slide)!.async('string');
	// Each member keeps the numbers of the file.
	for (const x of ['2000000', '4000000']) expect(written).toContain(`x="${x}" y="3000000"`);
	const reloaded = await new PptxHandler().load(saved.buffer as ArrayBuffer);
	close(onSlide(reloaded.slides[0]!.elements));
});
it('writes ink that stays in a group inside its envelope and child space', async () => {
	const fixture = new URL('../../__tests__/fixtures/e2e/ink-contentpart.pptx', import.meta.url);
	const source = await JSZip.loadAsync(await readFile(fixture));
	const slide = 'ppt/slides/slide1.xml';
	const start = groupStart.replace(
		'<a:chOff x="762000" y="508000"/><a:chExt cx="6350000" cy="2621000"/>',
		'<a:chOff x="1524000" y="1016000"/><a:chExt cx="12700000" cy="5242000"/>',
	);
	let xml = await source.file(slide)!.async('string');
	xml = xml
		.replace('</p:grpSpPr><p:sp>', `</p:grpSpPr>${start}<p:sp>`)
		.replace('</mc:AlternateContent></p:spTree>', '</mc:AlternateContent></p:grpSp></p:spTree>');
	source.file(slide, xml);
	const handler = new PptxHandler();
	const { slides } = await handler.load(await source.generateAsync({ type: 'arraybuffer' }));
	const [group, ...others] = slides[0]!.elements;
	const edited = {
		...group,
		children: (group as { children: PptxElement[] }).children.map((child) => ({
			...child,
			x: child.x + 1,
		})),
	} as PptxElement;
	const bytes = await handler.save([{ ...slides[0]!, elements: [edited, ...others] }]);
	const written = await (await JSZip.loadAsync(bytes)).file(slide)!.async('string');
	// One pixel is 19050 of the child space's units here.
	expect(written).toMatch(
		/<mc:AlternateContent[^>]*><mc:Choice Requires="p14"><p:contentPart[\s\S]*<a:off x="1543050" y="1905000"/u,
	);
	expect(written.match(/<p:contentPart/gu)).toHaveLength(1);
});
