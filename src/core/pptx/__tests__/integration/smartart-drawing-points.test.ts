/**
 * A saved SmartArt drawing over the whole gallery: each `dsp:sp` names a presentation point of its
 * own, every reference in the data part resolves, and nothing is lost when a diagram is laid out
 * again, saved, reopened and saved once more, also after a node was deleted.
 */
import { readFileSync, readdirSync } from 'node:fs';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { setDiagramNodeText } from '../../../diagram/edit';
import { descendants } from '../../../diagram/dom';
import { children, first, NS, parseXml, type XmlElement } from '../../../xml/index';
import { PptxHandler } from '../../core/PptxHandler';
import type { SmartArtPptxElement } from '../../core/types/elements';
import type { PptxSmartArtData } from '../../core/types/smart-art';
import {
	addSmartArtNode,
	removeSmartArtNode,
	reorderSmartArtNode,
} from '../../core/utils/smartart-editing';
import { regenerateSmartArtDrawingShapes } from '../../core/utils/smartart-relayout';
import type { PptxData } from '../../index';

const gallery = new URL('../fixtures/smartart-gallery/', import.meta.url);
const decks = readdirSync(gallery).filter((name) => name.endsWith('.pptx'));

const buffer = (bytes: Uint8Array) =>
	bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
const source = (name: string) => buffer(readFileSync(new URL(name, gallery)));

function diagramOf(data: PptxData): SmartArtPptxElement & { smartArtData: PptxSmartArtData } {
	const element = data.slides
		.flatMap((slide) => slide.elements)
		.find((item): item is SmartArtPptxElement => item.type === 'smartArt');
	if (!element?.smartArtData) throw new Error('missing SmartArt');
	return element as SmartArtPptxElement & { smartArtData: PptxSmartArtData };
}

async function open(bytes: ArrayBuffer) {
	const handler = new PptxHandler();
	const data = await handler.load(bytes);
	const element = diagramOf(data);
	return { element, save: async () => buffer(await handler.save(data.slides)) };
}

const stale = (data: PptxSmartArtData): PptxSmartArtData => ({
	...data,
	drawingShapes: [],
	drawingDirty: true,
});

async function parts(bytes: ArrayBuffer): Promise<Map<string, string>> {
	const zip = await JSZip.loadAsync(bytes);
	const found = new Map<string, string>();
	for (const path of Object.keys(zip.files)) {
		const name = /^ppt\/diagrams\/(\w+?)\d*\.xml$/u.exec(path)?.[1];
		if (name) found.set(name, await zip.file(path)!.async('string'));
	}
	return found;
}

/** What is wrong with the ids of a data part and its drawing. */
function problems(data: string, drawing: string): string[] {
	const root = parseXml(data).documentElement;
	const attr = (item: XmlElement, name: string) => item.getAttribute(name) ?? '';
	const points = children(first(root, 'ptLst', NS.dgm)!, 'pt', NS.dgm);
	const edges = children(first(root, 'cxnLst', NS.dgm)!, 'cxn', NS.dgm);
	const shapes = descendants(parseXml(drawing).documentElement, 'sp').map((shape) =>
		attr(shape, 'modelId'),
	);
	const ids = new Set(points.map((point) => attr(point, 'modelId')));
	const edgeIds = new Set(edges.map((edge) => attr(edge, 'modelId')));
	const presentation = new Set(
		points.filter((point) => attr(point, 'type') === 'pres').map((point) => attr(point, 'modelId')),
	);
	const found: string[] = [];
	if (ids.size !== points.length) found.push('two points share an id');
	if (edgeIds.size !== edges.length) found.push('two connections share an id');
	if (new Set(shapes).size !== shapes.length) found.push('two shapes share a point');
	for (const shape of shapes) if (!presentation.has(shape)) found.push(`shape ${shape}`);
	for (const edge of edges)
		for (const name of ['srcId', 'destId', 'parTransId', 'sibTransId']) {
			const id = attr(edge, name);
			if (id && id !== '0' && !ids.has(id)) found.push(`${attr(edge, 'type')} ${name} ${id}`);
		}
	for (const point of points) {
		const edge = attr(point, 'cxnId');
		if (edge && edge !== '0' && !edgeIds.has(edge)) found.push(`${attr(point, 'type')} cxnId`);
		const owner = first(point, 'prSet', NS.dgm)?.getAttribute('presAssocID');
		if (owner && !ids.has(owner)) found.push(`presAssocID ${owner}`);
	}
	return found;
}

/** The words of each shape, in drawing order. */
const words = (shapes: PptxSmartArtData['drawingShapes'] = []) =>
	shapes.map((shape) => (shape.text ?? '').replace(/\s+/gu, ' ').trim());

/** Which shapes of a drawing show a picture, in drawing order. */
const pictures = (shapes: PptxSmartArtData['drawingShapes'] = []) =>
	shapes.map((shape) => Boolean(shape.fillImageUrl));

describe('a SmartArt drawing laid out again', () => {
	it.each(decks)('%s keeps its shapes over two saves', async (name) => {
		const original = await open(source(name));
		original.element.smartArtData = stale(original.element.smartArtData);
		const { smartArtData, width, height } = original.element;
		const expected = regenerateSmartArtDrawingShapes(smartArtData, width, height);
		const once = await original.save();
		const saved = await parts(once);
		expect(problems(saved.get('data')!, saved.get('drawing')!)).toEqual([]);

		const reopened = await open(once);
		expect(words(reopened.element.smartArtData.drawingShapes)).toEqual(words(expected));
		expect(pictures(reopened.element.smartArtData.drawingShapes)).toEqual(pictures(expected));
		expect(reopened.element.smartArtData.nodes.map((node) => node.text)).toEqual(
			smartArtData.nodes.map((node) => node.text),
		);
		reopened.element.smartArtData = stale(reopened.element.smartArtData);
		const twice = await parts(await reopened.save());
		expect(problems(twice.get('data')!, twice.get('drawing')!)).toEqual([]);
		// The second save finds every point the first one bound: it adds none.
		expect(twice.get('data')!.match(/<dgm:pt /gu)).toHaveLength(
			saved.get('data')!.match(/<dgm:pt /gu)!.length,
		);
	});
});

/** Edits the diagram of `name`, saves it, and checks the ids and the words of the saved copy. */
async function edited(name: string, edit: (data: PptxSmartArtData) => PptxSmartArtData) {
	const deck = await open(source(name));
	const before = (await parts(source(name))).get('data')!;
	deck.element.smartArtData = edit(deck.element.smartArtData);
	const bytes = await deck.save();
	const saved = await parts(bytes);
	const reopened = (await open(bytes)).element.smartArtData;
	expect(problems(saved.get('data')!, saved.get('drawing')!)).toEqual([]);
	return { deck, before, data: saved.get('data')!, reopened };
}

/** `id` as a regular expression reads it: every character that means something there escaped. */
const literal = (id: string) => id.replace(/[\\^$.*+?()[\]{}|]/gu, '\\$&');
const pointCount = (data: string) => data.match(/<dgm:pt /gu)!.length;

describe('a SmartArt edit on the presentation points PowerPoint saved', () => {
	const hierarchy = 'hierarchy--hier5.pptx';

	it.each([
		hierarchy,
		'half-circle-organization-chart--hier5.pptx',
		'basic-cycle--flat3.pptx',
		'circle-accent-timeline--hier5.pptx',
		'gear--hier5.pptx',
	])('%s: a changed text keeps every shape on the point it had', async (name) => {
		const deck = await open(source(name));
		const shapes = deck.element.smartArtData.drawingShapes!.map((shape) => shape.id);
		const { data, before, reopened } = await edited(name, (current) =>
			setDiagramNodeText(current, current.nodes[0]!.id, 'Changed'),
		);
		expect(reopened.drawingShapes!.map((shape) => shape.id)).toEqual(shapes);
		expect(pointCount(data)).toBe(pointCount(before));
		expect(reopened.nodes[0]!.text).toBe('Changed');
	});

	it('binds a hierarchy laid out again to its background and text points', async () => {
		const deck = await open(source(hierarchy));
		const boxes = (data: PptxSmartArtData) => data.drawingShapes!.map((shape) => shape.id).sort();
		const { data, before, reopened } = await edited(hierarchy, stale);
		expect(boxes(reopened)).toEqual(boxes(deck.element.smartArtData));
		expect(pointCount(data)).toBe(pointCount(before));
	});

	it('keeps the colour of the words of a diagram laid out again', async () => {
		const colors = (data: PptxSmartArtData) =>
			(data.drawingShapes ?? [])
				.filter((shape) => shape.text)
				.map((shape) => shape.fontColor?.toUpperCase());
		// Dark words on the light panels of a hierarchy, light ones on the boxes of a list.
		const dark = await edited(hierarchy, stale);
		expect(new Set(colors(dark.reopened))).toEqual(new Set(['#000000']));
		const light = await edited('basic-block-list--flat3.pptx', stale);
		expect(new Set(colors(light.reopened))).toEqual(new Set(['#FFFFFF']));
	});

	it.each([hierarchy, 'organization-chart--hier5.pptx', 'basic-process--flat3.pptx'])(
		'%s: a deleted node takes its own points along and no others',
		async (name) => {
			const { data, before, reopened } = await edited(name, (current) =>
				removeSmartArtNode(current, current.nodes[1]!.id),
			);
			const removed = [...before.matchAll(/<dgm:pt modelId="([^"]+)"/gu)]
				.map((match) => match[1]!)
				.filter((id) => !data.includes(`<dgm:pt modelId="${id}"`));
			const owned = parseOwned(before, removed[0]!);
			expect(new Set(removed)).toEqual(owned);
			expect(reopened.nodes).toHaveLength(
				(await open(source(name))).element.smartArtData.nodes.length - 1,
			);
		},
	);

	it('keeps what a deleted node shared with something this package does not know', async () => {
		const zip = await JSZip.loadAsync(readFileSync(new URL(hierarchy, gallery)));
		const path = 'ppt/diagrams/data1.xml';
		const data = await zip.file(path)!.async('string');
		const { element } = await open(source(hierarchy));
		const node = element.smartArtData.nodes[1]!.id;
		const box = new RegExp(
			`<dgm:pt modelId="([^"]+)" type="pres"><dgm:prSet presAssocID="${literal(node)}" presName="text2"`,
			'u',
		).exec(data)![1]!;
		const known = '{0D0E0000-0000-4000-8000-000000000001}';
		zip.file(
			path,
			data
				.replace('</dgm:ptLst>', `<dgm:pt modelId="${known}" type="future"/></dgm:ptLst>`)
				.replace(
					'</dgm:cxnLst>',
					`<dgm:cxn modelId="{0D0E0000-0000-4000-8000-000000000002}" type="unknownRelationship" srcId="${known}" destId="${box}" srcOrd="0" destOrd="0"/></dgm:cxnLst>`,
				),
		);
		const deck = await open(buffer(await zip.generateAsync({ type: 'uint8array' })));
		deck.element.smartArtData = removeSmartArtNode(deck.element.smartArtData, node);
		const saved = (await parts(await deck.save())).get('data')!;
		for (const id of [known, box]) expect(saved).toContain(`<dgm:pt modelId="${id}"`);
		expect(saved).toContain('type="unknownRelationship"');
		expect(saved).not.toContain(`<dgm:pt modelId="${node}"`);
	});

	it('writes a node back that Undo returned after a save, with its transitions', async () => {
		const deck = await open(source(hierarchy));
		const full = deck.element.smartArtData;
		deck.element.smartArtData = removeSmartArtNode(full, full.nodes[1]!.id);
		await deck.save();
		deck.element.smartArtData = stale(full);
		const bytes = await deck.save();
		const saved = await parts(bytes);
		expect(problems(saved.get('data')!, saved.get('drawing')!)).toEqual([]);
		const { drawingShapes, nodes } = (await open(bytes)).element.smartArtData;
		expect(words(drawingShapes).filter(Boolean).sort()).toEqual(
			full.nodes.map((node) => node.text).sort(),
		);
		expect(nodes).toHaveLength(full.nodes.length);
	});

	it.each([hierarchy, 'basic-block-list--flat3.pptx', 'continuous-cycle--flat3.pptx'])(
		'%s: a moved and an added node stay where they were put',
		async (name) => {
			const order: string[][] = [];
			const { reopened } = await edited(name, (current) => {
				const moved = reorderSmartArtNode(current, current.nodes[1]!.id, 1);
				const next = stale(addSmartArtNode(moved, 'Added', current.nodes[2]!.id));
				order.push(words(regenerateSmartArtDrawingShapes(next, 800, 500)));
				return next;
			});
			expect(words(reopened.drawingShapes)).toEqual(order[0]);
			expect(words(reopened.drawingShapes).join('|')).toMatch(
				name === hierarchy ? /Three.*Added.*Two/u : /Gamma.*Added.*Beta/u,
			);
		},
	);

	it('leaves the parts of a diagram nobody touched as they are', async () => {
		for (const name of [hierarchy, 'picture-grid--flat3.pptx', 'gear--flat3.pptx']) {
			const deck = await open(source(name));
			deck.element.x += 10;
			expect(await parts(await deck.save())).toEqual(await parts(source(name)));
		}
	});
});

/** The points that were in the data part for one node alone: its own, its transitions and theirs. */
function parseOwned(data: string, node: string): Set<string> {
	const edge = new RegExp(`<dgm:cxn (?![^>]*type=)[^>]*destId="${literal(node)}"[^>]*>`, 'u').exec(
		data,
	)![0];
	const own = new Set([
		node,
		...['parTransId', 'sibTransId'].map(
			(name) => new RegExp(`${name}="([^"]+)"`, 'u').exec(edge)![1]!,
		),
	]);
	for (const [, id, owner] of data.matchAll(
		/<dgm:pt modelId="([^"]+)" type="pres"><dgm:prSet presAssocID="([^"]+)"/gu,
	))
		if (own.has(owner!)) own.add(id!);
	return own;
}
