/**
 * A group nested inside a SCALED group (an outer group whose
 * `a:ext` differs from its `a:chExt`) must keep its box and its members when a
 * save does not touch it, and must re-wrap correctly when one of its members
 * moves.
 *
 * The deck is built here (one slide, hand-written XML, no third-party content)
 * on top of an existing small fixture's package. "Scaled card" has scale 0.5
 * (ext 3000000x1600000 over chExt 6000000x3200000) and holds "Scaled inner", a
 * group of its own with scale 0.5 (ext 800000x400000 over chExt 1600000x800000)
 * and one member, "Inner dot". On screen the dot is 400000 * 0.5 * 0.5 EMU wide.
 *
 * Why it failed before: the members of a nested group are stored scaled by
 * EVERY ancestor group above it, but `isGroupChildUnchanged`,
 * `invertChildIntoGroupSpace` and `rewrapGroupOwnBox` divided only by the
 * nested group's own scale, so the dot looked moved and was written back
 * through the wrong scale.
 */
import { readFileSync } from 'node:fs';
import path from 'node:path';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import type { PptxElement } from '../../core/types';
import { groupElements } from '../../core/utils/group-ops';
import { updateElementInTree } from '../../editor/render/group-drill';
import { PptxHandler } from '../../index';
import { requireFixture } from '../require-fixture';

const BASE_DECK = path.resolve(__dirname, '../fixtures/e2e/linked-textbox.pptx');

const NS =
	'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
	'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
	'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';

type Pair = readonly [number, number];

function shape(
	id: number,
	name: string,
	off: Pair,
	ext: Pair,
	fill: string | undefined,
	text = '',
): string {
	const body = text
		? `<a:p><a:r><a:rPr lang="en-US" sz="1800"/><a:t>${text}</a:t></a:r></a:p>`
		: '<a:p><a:endParaRPr lang="en-US"/></a:p>';
	const fillXml = fill ? `<a:solidFill><a:srgbClr val="${fill}"/></a:solidFill>` : '<a:noFill/>';
	return (
		`<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
		`<p:spPr><a:xfrm><a:off x="${off[0]}" y="${off[1]}"/><a:ext cx="${ext[0]}" cy="${ext[1]}"/></a:xfrm>` +
		`<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${fillXml}</p:spPr>` +
		`<p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>${body}</p:txBody></p:sp>`
	);
}

function group(
	id: number,
	name: string,
	off: Pair,
	ext: Pair,
	chOff: Pair,
	chExt: Pair,
	children: readonly string[],
): string {
	return (
		`<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
		`<p:grpSpPr><a:xfrm><a:off x="${off[0]}" y="${off[1]}"/><a:ext cx="${ext[0]}" cy="${ext[1]}"/>` +
		`<a:chOff x="${chOff[0]}" y="${chOff[1]}"/><a:chExt cx="${chExt[0]}" cy="${chExt[1]}"/></a:xfrm></p:grpSpPr>` +
		`${children.join('')}</p:grpSp>`
	);
}

/** Scale-0.5 card holding a scale-0.5 inner group (and, optionally, a third level). */
function slideXml(withThirdLevel: boolean): string {
	const dot = shape(42, 'Inner dot', [100000, 100000], [400000, 400000], '10B981');
	const innerKids = withThirdLevel
		? [
				dot,
				group(
					50,
					'Innermost',
					[300000, 300000],
					[200000, 100000],
					[0, 0],
					[200000, 100000],
					[shape(51, 'Innermost dot', [0, 0], [200000, 100000], 'EF4444')],
				),
			]
		: [dot];
	const inner = group(
		41,
		'Scaled inner',
		[500000, 1000000],
		[800000, 400000],
		[0, 0],
		[1600000, 800000],
		innerKids,
	);
	const card = group(
		40,
		'Scaled card',
		[5300000, 1500000],
		[3000000, 1600000],
		[200000, 300000],
		[6000000, 3200000],
		[
			shape(43, 'Scaled background', [200000, 300000], [6000000, 3200000], 'FEF3C7'),
			shape(45, 'Scaled text', [1700000, 900000], [3000000, 600000], undefined, 'Scaled'),
			inner,
		],
	);
	const title = shape(31, 'Slide title', [500000, 300000], [8000000, 700000], undefined, 'Title');
	return (
		`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld ${NS}><p:cSld><p:spTree>` +
		'<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
		'<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>' +
		`${title}${card}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`
	);
}

/** An unscaled card group (chOff == off, as PowerPoint writes it) and a top-level label. */
function cardSlideXml(): string {
	const card = group(
		10,
		'Composable card',
		[1000000, 1500000],
		[4000000, 1600000],
		[1000000, 1500000],
		[4000000, 1600000],
		[
			shape(11, 'Card background', [1000000, 1500000], [4000000, 1600000], 'EEF2FF'),
			shape(12, 'Icon', [1300000, 1700000], [600000, 600000], '4F46E5'),
			shape(13, 'Card text', [2100000, 1900000], [2600000, 600000], undefined, 'Composable'),
		],
	);
	const label = shape(
		30,
		'Reference label',
		[1000000, 3600000],
		[2600000, 500000],
		undefined,
		'Ref',
	);
	return (
		`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld ${NS}><p:cSld><p:spTree>` +
		'<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
		'<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>' +
		`${card}${label}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`
	);
}

async function buildDeck(
	withThirdLevel = false,
	slide = slideXml(withThirdLevel),
): Promise<ArrayBuffer> {
	const base = readFileSync(requireFixture(BASE_DECK));
	const zip = await JSZip.loadAsync(base);
	zip.file('ppt/slides/slide1.xml', slide);
	return zip.generateAsync({ type: 'arraybuffer' });
}

interface Xfrm {
	off: { x: number; y: number };
	ext: { cx: number; cy: number };
	chOff?: { x: number; y: number };
	chExt?: { cx: number; cy: number };
}

function attrs(source: string | undefined, a: string, b: string): [number, number] | undefined {
	if (source === undefined) {
		return undefined;
	}
	return [
		Number(new RegExp(`(?:^|\\s)${a}="(-?\\d+)"`, 'u').exec(source)?.[1]),
		Number(new RegExp(`(?:^|\\s)${b}="(-?\\d+)"`, 'u').exec(source)?.[1]),
	];
}

/** The `a:xfrm` that follows the `p:cNvPr` with this name (a group's own transform, a shape's own). */
function xfrmOf(xml: string, name: string): Xfrm {
	const at = xml.indexOf(`name="${name}"`);
	if (at === -1) {
		throw new Error(`No element named ${name}`);
	}
	const rest = xml.slice(at);
	const block = /<a:xfrm[^>]*>([\s\S]*?)<\/a:xfrm>/u.exec(rest)?.[1] ?? '';
	const tag = (t: string): string | undefined =>
		new RegExp(`<a:${t}([^>]*)>`, 'u').exec(block)?.[1];
	const off = attrs(tag('off'), 'x', 'y')!;
	const ext = attrs(tag('ext'), 'cx', 'cy')!;
	const chOff = attrs(tag('chOff'), 'x', 'y');
	const chExt = attrs(tag('chExt'), 'cx', 'cy');
	return {
		off: { x: off[0], y: off[1] },
		ext: { cx: ext[0], cy: ext[1] },
		...(chOff ? { chOff: { x: chOff[0], y: chOff[1] } } : {}),
		...(chExt ? { chExt: { cx: chExt[0], cy: chExt[1] } } : {}),
	};
}

async function savedSlideXml(bytes: ArrayBuffer | Uint8Array): Promise<string> {
	const zip = await JSZip.loadAsync(bytes);
	const xml = await zip.file('ppt/slides/slide1.xml')?.async('string');
	if (xml === undefined) {
		throw new Error('Missing ppt/slides/slide1.xml');
	}
	return xml;
}

function mapElements(
	elements: readonly PptxElement[],
	edit: (el: PptxElement) => PptxElement,
): PptxElement[] {
	return elements.map((el) => {
		const edited = edit(el);
		return edited.type === 'group'
			? { ...edited, children: mapElements(edited.children, edit) }
			: edited;
	});
}

interface Box {
	x: number;
	y: number;
	w: number;
	h: number;
}

/** Slide-space box (pixels) of every named element, accumulating each group's origin. */
function slideBoxes(
	elements: readonly PptxElement[],
	originX = 0,
	originY = 0,
	into = new Map<string, Box>(),
): Map<string, Box> {
	for (const el of elements) {
		into.set(el.name ?? el.id, {
			x: originX + el.x,
			y: originY + el.y,
			w: el.width,
			h: el.height,
		});
		if (el.type === 'group') {
			slideBoxes(el.children, originX + el.x, originY + el.y, into);
		}
	}
	return into;
}

const NAMES = ['Scaled card', 'Scaled inner', 'Inner dot', 'Scaled background', 'Scaled text'];

describe('a group nested inside a scaled group', () => {
	it('keeps every untouched group box and member verbatim when a top-level element is moved and the slide is saved', async () => {
		const source = await buildDeck();
		const sourceXml = await savedSlideXml(source);
		const handler = new PptxHandler();
		const data = await handler.load(source.slice(0));
		const slide = data.slides[0]!;

		const edited = {
			...slide,
			isDirty: true,
			elements: mapElements(slide.elements, (el) =>
				el.name === 'Slide title' ? { ...el, x: el.x + 30 } : el,
			),
		};
		const saved = await handler.save([edited]);
		const savedXml = await savedSlideXml(saved);

		for (const name of NAMES) {
			expect(xfrmOf(savedXml, name), name).toStrictEqual(xfrmOf(sourceXml, name));
		}
		expect(xfrmOf(savedXml, 'Scaled inner')).toStrictEqual({
			off: { x: 500000, y: 1000000 },
			ext: { cx: 800000, cy: 400000 },
			chOff: { x: 0, y: 0 },
			chExt: { cx: 1600000, cy: 800000 },
		});
		expect(xfrmOf(savedXml, 'Inner dot')).toStrictEqual({
			off: { x: 100000, y: 100000 },
			ext: { cx: 400000, cy: 400000 },
		});
	});

	it('keeps the nested group verbatim on the save path that has no save context', async () => {
		const source = await buildDeck();
		const sourceXml = await savedSlideXml(source);
		const handler = new PptxHandler();
		const data = await handler.load(source.slice(0));
		const card = findByName(data.slides[0]!.elements, 'Scaled card')!;
		// `buildGroupShapeXml` is protected and its only caller passes a save context; the raw-markup path under it
		// (`serializeGroupChildFromRawXml`, `buildGroupChildXml`) is reached only by calling it without one.
		const grpXml = (
			handler as unknown as { runtime: { buildGroupShapeXml: (g: PptxElement) => unknown } }
		).runtime.buildGroupShapeXml(card);
		const xml = JSON.stringify(grpXml);
		const inner =
			/"a:off":\{"@_x":"(\d+)","@_y":"(\d+)"\},"a:ext":\{"@_cx":"(\d+)","@_cy":"(\d+)"\},"a:chOff":\{"@_x":"(\d+)","@_y":"(\d+)"\},"a:chExt":\{"@_cx":"(\d+)","@_cy":"(\d+)"\}/gu;
		const boxes = [...xml.matchAll(inner)].map((m) => m.slice(1).map(Number));
		const want = xfrmOf(sourceXml, 'Scaled inner');
		expect(boxes).toContainEqual([
			want.off.x,
			want.off.y,
			want.ext.cx,
			want.ext.cy,
			want.chOff!.x,
			want.chOff!.y,
			want.chExt!.cx,
			want.chExt!.cy,
		]);
	});

	it('keeps a third nesting level verbatim as well', async () => {
		const source = await buildDeck(true);
		const sourceXml = await savedSlideXml(source);
		const handler = new PptxHandler();
		const data = await handler.load(source.slice(0));
		const slide = data.slides[0]!;
		const edited = {
			...slide,
			isDirty: true,
			elements: mapElements(slide.elements, (el) =>
				el.name === 'Slide title' ? { ...el, y: el.y + 20 } : el,
			),
		};
		const savedXml = await savedSlideXml(await handler.save([edited]));
		for (const name of [...NAMES, 'Innermost', 'Innermost dot']) {
			expect(xfrmOf(savedXml, name), name).toStrictEqual(xfrmOf(sourceXml, name));
		}
	});

	it('writes a moved member back through every enclosing scale: re-opened, only that member moved', async () => {
		const source = await buildDeck();
		const handler = new PptxHandler();
		const data = await handler.load(source.slice(0));
		const slide = data.slides[0]!;
		const before = slideBoxes(slide.elements);

		const edited = {
			...slide,
			isDirty: true,
			elements: mapElements(slide.elements, (el) =>
				el.name === 'Inner dot' ? { ...el, x: el.x + 6 } : el,
			),
		};
		const saved = await handler.save([edited]);
		const reopened = await new PptxHandler().load(saved.slice(0));
		const after = slideBoxes(reopened.slides[0]!.elements);

		// "Scaled inner" holds only the dot, so PowerPoint's tight re-wrap
		// (see group-tight-rewrap.ts) makes its box the dot's new box; the card
		// still spans its background, so it does not change.
		const dotAfter = { ...before.get('Inner dot')!, x: before.get('Inner dot')!.x + 6 };
		const expectedAfter = new Map(before);
		expectedAfter.set('Inner dot', dotAfter);
		expectedAfter.set('Scaled inner', dotAfter);

		for (const [name, expected] of expectedAfter) {
			const actual = after.get(name)!;
			expect(actual.x, `${name} x`).toBeCloseTo(expected.x, 0);
			expect(actual.y, `${name} y`).toBeCloseTo(expected.y, 0);
			expect(actual.w, `${name} w`).toBeCloseTo(expected.w, 0);
			expect(actual.h, `${name} h`).toBeCloseTo(expected.h, 0);
		}
	});
});

describe('a loaded group that a person grouped with another element in the editor', () => {
	it('keeps the loaded group where it is when one of its members changes and the slide is saved', async () => {
		const source = await buildDeck(false, cardSlideXml());
		const handler = new PptxHandler();
		const data = await handler.load(source.slice(0));
		const slide = data.slides[0]!;

		const byName = (name: string): PptxElement => {
			const found = [...slideBoxes(slide.elements).keys()].includes(name)
				? findByName(slide.elements, name)
				: undefined;
			if (!found) {
				throw new Error(`No element named ${name}`);
			}
			return found;
		};
		const grouped = groupElements(
			slide.elements,
			[byName('Composable card').id, byName('Reference label').id],
			'group-editor-1',
		);
		expect(grouped.groupId).toBe('group-editor-1');
		const cardTextId = byName('Card text').id;
		const cardTextBefore = slideBoxes(grouped.elements).get('Card text')!;
		const moved = updateElementInTree(grouped.elements, cardTextId, { y: cardTextBefore.y + 20 });
		const live = slideBoxes(moved);

		const saved = await handler.save([{ ...slide, isDirty: true, elements: moved }]);
		const reopened = slideBoxes((await new PptxHandler().load(saved.slice(0))).slides[0]!.elements);

		for (const name of [
			'Composable card',
			'Card background',
			'Icon',
			'Card text',
			'Reference label',
		]) {
			const expected = live.get(name)!;
			const actual = reopened.get(name)!;
			expect(actual.x, `${name} x`).toBeCloseTo(expected.x, 0);
			expect(actual.y, `${name} y`).toBeCloseTo(expected.y, 0);
			expect(actual.w, `${name} w`).toBeCloseTo(expected.w, 0);
			expect(actual.h, `${name} h`).toBeCloseTo(expected.h, 0);
		}
	});
});

function findByName(elements: readonly PptxElement[], name: string): PptxElement | undefined {
	for (const el of elements) {
		if (el.name === name) {
			return el;
		}
		if (el.type === 'group') {
			const inner = findByName(el.children, name);
			if (inner) {
				return inner;
			}
		}
	}
	return undefined;
}
