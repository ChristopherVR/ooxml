import { strToU8, zipSync } from 'fflate';
import JSZip from 'jszip';
import * as Y from 'yjs';

import { readCarried, writeCarried } from '../../../pptx/core/carried/format';
import { digestOf } from '../../../pptx/core/carried/chart-digest';
import { completeElement } from '../../../pptx/core/carried/complete';
import { createCopySource } from '../../../pptx/core/carried/copy-source';
import { layoutTexts } from '../../../pptx/core/carried/layout-chain';
import { placeSharedLayout } from '../../../pptx/core/carried/place-layout';
import { SourceFile } from '../../../pptx/core/carried/source-file';
import { checkedText, hasMacros } from '../../../pptx/core/carried/source-parts';
import { PresentationBuilder } from '../../../pptx/core/builders/sdk/PresentationBuilder';
import { guardSharedContent } from '../../../pptx/core/core/runtime/shared-content-guard';
import { SharedPresentationSave } from '../../../pptx/core/core/runtime/shared-presentation-save';
import type {
	PptxElement,
	PptxImageLikeElement,
	PptxSlide,
	PptxSmartArtData,
	TextPptxElement,
	TextSegment,
} from '../../../pptx/core/types';
import { PptxHandler } from '../../../pptx/core/PptxHandler';
import { formatAutoNumberMarker } from '../../../pptx/core/utils/auto-number-format';
import {
	listPictureLayouts,
	pictureLayoutSmartArt,
} from '../../../pptx/core/utils/smartart-builtin-layouts/picture-layout';
import { relayoutSmartArt } from '../../../pptx/core/utils/smartart-relayout';
import { originsOf } from '../../../pptx/core/utils/shared-model';
import { slidePartMark } from '../../../pptx/core/utils/slide-part-mark';
import { planEffectGraph } from '../../../pptx/editor/render/effect-graph-plan';
import { attachRoomParts } from '../../../pptx/editor/render/collaboration-parts';
import { packPart } from '../../../pptx/editor/render/collaboration-parts-store';
import { reconcileSlidesInYDoc } from '../../../pptx/editor/render/collaboration-reconcile';
import {
	configureCollaborationMedia,
	readSlidesFromYDoc,
	writeSlidesToYDoc,
	type YDocLike,
	type YjsFactories,
	YDOC_EDITS_KEY,
	YDOC_MEDIA_KEY,
	YDOC_SLIDES_KEY,
} from '../../../pptx/editor/render/collaboration-sync';
import type { SecurityCase } from '../case';

const SAFE_ID = /^[A-Za-z0-9\-._~/%]+$/u;
const factories = {
	createMap: () => new Y.Map(),
	createArray: () => new Y.Array(),
	createText: () => new Y.Text(),
} as unknown as YjsFactories;

/** What a second participant reads after a first one shares `elements` on one slide. */
function received(elements: Record<string, unknown>[]): Record<string, unknown>[] {
	const sender = new Y.Doc();
	const slide = { id: 'ppt/slides/slide1.xml', rId: 'rId2', slideNumber: 1, elements };
	writeSlidesToYDoc([slide as unknown as PptxSlide], sender as unknown as YDocLike, factories);
	const receiver = new Y.Doc();
	Y.applyUpdate(receiver, Y.encodeStateAsUpdate(sender));
	const [first] = readSlidesFromYDoc(receiver as unknown as YDocLike);
	return (first?.elements ?? []) as unknown as Record<string, unknown>[];
}

const box = { x: 0, y: 0, width: 10, height: 10 };

export const cases: readonly SecurityCase[] = [
	{
		name: 'a file inserted into a slide never takes a room over its media budget',
		limits: { ms: 6_000, heapMb: 192 },
		run() {
			const maxBytes = 64 * 1024;
			const doc = new Y.Doc();
			const room = doc as unknown as YDocLike;
			configureCollaborationMedia(room, { maxBytes });
			const file = (fill: string) => `data:image/png;base64,${fill.repeat(maxBytes)}`;
			const elements = ['A', 'B'].map((fill, at) => ({
				...box,
				id: `e${at}`,
				type: 'picture',
				imageData: file(fill),
				// What an element pasted from another file brings along is one of its files.
				carriedParts: `{"v":1,"relations":[],"links":[]}${' '.repeat(maxBytes)}${fill}`,
			}));
			const slide = { id: 'ppt/slides/slide1.xml', rId: 'rId2', slideNumber: 1, elements };
			reconcileSlidesInYDoc([slide as unknown as PptxSlide], room, factories);
			const update = Y.encodeStateAsUpdate(doc);
			const receiver = new Y.Doc();
			Y.applyUpdate(receiver, update);
			const [read] = readSlidesFromYDoc(receiver as unknown as YDocLike);
			return {
				withinBudget: update.length < maxBytes,
				codes: [...new Set(read?.warnings?.map(({ code }) => code))],
			};
		},
		expected: { withinBudget: true, codes: ['COLLABORATION_MEDIA_WITHHELD'] },
	},
	{
		name: 'a part name in the model never replaces a part of another kind',
		limits: { ms: 12_000, heapMb: 256 },
		async run() {
			const { handler, data, createSlide } = await PresentationBuilder.create();
			data.slides.push(createSlide('Blank').build(), createSlide('Blank').build());
			await handler.save(data.slides);
			const [first, second] = data.slides;
			if (!first || !second) return null;
			// The part the first save gave the slide, which keeps an id of its own.
			const target = slidePartMark(second) ?? '';
			const customerData = [{ id: target, data: '<other/>', contentType: 'application/xml' }];
			const doc = new Y.Doc();
			const room = doc as unknown as YDocLike;
			writeSlidesToYDoc([{ ...first, customerData }], room, factories);
			const received = readSlidesFromYDoc(room)[0]?.customerData ?? null;
			// The writer holds without the room's check too: a host can pass the same model.
			Object.assign(first, {
				customerData,
				slideSynchronization: {
					serverSlideId: '1',
					serverSlideModifiedTime: '',
					clientInsertedTime: '',
					partPath: target,
				},
			});
			first.elements.push({
				...box,
				id: 'clip',
				type: 'media',
				mediaType: 'video',
				mediaPath: target,
				mediaData: 'data:video/mp4;base64,AAAA',
			} as unknown as PptxSlide['elements'][number]);
			const png = 'data:image/png;base64,iVBORw0KGgo=';
			const presentation = 'ppt/presentation.xml';
			const layout = 'ppt/slideLayouts/slideLayout1.xml';
			first.elements.push(
				...([
					{ type: 'zoom', zoomType: 'slide', targetSlideIndex: 1, imagePath: presentation },
					// The first names the part, the second would write it as its own.
					{ type: 'media', mediaType: 'video', mediaPath: layout },
					{ type: 'media', mediaType: 'video', mediaPath: layout, mediaData: png },
					{ type: 'picture', imagePath: 'PPT/MEDIA/image1.png' },
					{ type: 'picture' },
				].map((fields, index) => ({
					...box,
					id: `more-${index}`,
					...(fields.type === 'media' ? {} : { imageData: png }),
					...fields,
				})) as unknown as PptxSlide['elements']),
			);
			second.customerData = [{ id: layout }, { id: layout, data: '<other/>' }];
			const chart = {
				...box,
				id: 'chart',
				type: 'chart',
				chartData: {
					chartType: 'bar',
					categories: ['A'],
					series: [{ name: 'S', values: [1] }],
				},
			} as unknown as PptxSlide['elements'][number];
			second.elements.push(chart);
			await handler.save(data.slides);
			if (chart.type === 'chart' && chart.chartData) {
				Object.assign(chart.chartData, {
					colorStylePartPath: layout,
					colorPalette: ['#FF0000'],
					colorStyleOriginalPalette: [],
					series: [{ name: 'S', values: [2] }],
				});
			}
			const zip = await JSZip.loadAsync(await handler.save(data.slides));
			const root = async (path: string) =>
				/<(p:\w+)/u.exec((await zip.file(path)?.async('string')) ?? '')?.[1] ?? null;
			const keys = Object.keys(zip.files).map((name) => name.toLowerCase());
			return {
				received,
				slide: await root(target),
				presentation: await root(presentation),
				layout: await root(layout),
				colorStyle: ((await zip.file(layout)?.async('string')) ?? '').includes('colorStyle'),
				oneSpelling: new Set(keys).size === keys.length,
			};
		},
		expected: {
			received: null,
			slide: 'p:sld',
			presentation: 'p:presentation',
			layout: 'p:sldLayout',
			colorStyle: false,
			oneSpelling: true,
		},
	},
	{
		name: 'room media reads the local blob without requesting addresses supplied by the deck',
		limits: { ms: 2_000, heapMb: 160 },
		async run() {
			const doc = new Y.Doc();
			const url = URL.createObjectURL(new Blob([new Uint8Array([1, 2])], { type: 'image/png' }));
			try {
				const sources = ['blob:https://other.test/picture', url + '?part=1', url];
				const elements = sources.map((imageData, index) => ({
					...box,
					id: 'picture-' + index,
					type: 'image',
					imageData,
				}));
				const slide = { id: 's1', slideNumber: 1, elements };
				writeSlidesToYDoc([slide as unknown as PptxSlide], doc as unknown as YDocLike, factories);
				await new Promise<void>((resolve) => setImmediate(resolve));
				const entries = doc.getMap<{ t: string; b: Uint8Array }>(YDOC_MEDIA_KEY);
				return Array.from(entries.values(), ({ t, b }) => [t, ...b]);
			} finally {
				URL.revokeObjectURL(url);
				doc.destroy();
			}
		},
		expected: [['image/png', 1, 2]],
	},
	{
		name: 'script URLs, mismatched types and markup ids a peer shares arrive inert',
		limits: { ms: 2_000, heapMb: 160 },
		run() {
			const [scriptUrl, markupFile, picture] = received([
				{ ...box, id: 'ole-1', type: 'ole', oleEmbeddedData: 'javascript:void 0' },
				{
					...box,
					id: 'ole-2"></style><i>',
					type: 'ole',
					oleEmbeddedData: 'data:text/html,<p>x</p>',
					oleEmbeddedMimeType: 'text/plain',
				},
				{ ...box, id: 'pic-1', type: 'image', imageData: 'data:text/html,<p>x</p>' },
			]);
			return {
				scriptUrl: scriptUrl?.oleEmbeddedData ?? null,
				claimedType: markupFile?.oleEmbeddedMimeType ?? null,
				safeId: SAFE_ID.test(String(markupFile?.id)),
				markupPicture: picture?.imageData ?? null,
			};
		},
		expected: { scriptUrl: null, claimedType: null, safeId: true, markupPicture: null },
	},
	{
		name: 'original picture resources from a peer must be local images',
		limits: { ms: 2_000, heapMb: 160 },
		run() {
			const [picture] = received([
				{
					...box,
					id: 'picture',
					type: 'picture',
					originalPictureData: 'data:text/html,<p>x</p>',
					originalPicturePath: 'https://example.invalid/remote.png',
				},
			]);
			return {
				data: picture?.originalPictureData ?? null,
				path: picture?.originalPicturePath ?? null,
			};
		},
		expected: { data: null, path: null },
	},
	{
		name: 'a picture diagram draws the pictures of its package and no other address',
		limits: { ms: 6_000, heapMb: 256 },
		async run() {
			const picture = { ...box, id: 'p', type: 'picture', imageData: 'data:image/png;base64,AA==' };
			const layout = listPictureLayouts().find(({ title }) => title === 'Picture Grid');
			const diagram = await pictureLayoutSmartArt(
				[picture as unknown as PptxImageLikeElement],
				layout?.id ?? '',
				{ id: 'd' },
			);
			if (typeof diagram === 'string' || !diagram.smartArtData) return diagram;
			const { pictureUrls, ...data } = diagram.smartArtData;
			const [part = ''] = Object.keys(pictureUrls ?? {});
			const drawn = (smartArtData: PptxSmartArtData) =>
				relayoutSmartArt(smartArtData, 400, 300).flatMap((shape) => shape.fillImageUrl ?? []);
			const linked = {
				...data,
				drawingShapes: [],
				pictureUrls: { [part]: 'https://pictures.test/a.png' },
			};
			const [shared] = received([{ ...diagram, smartArtData: linked }]);
			const { smartArtData } = shared as unknown as { smartArtData: PptxSmartArtData };
			return {
				own: drawn({ ...linked, pictureUrls: pictureUrls! }).length > 0,
				room: smartArtData.pictureUrls,
				fromRoom: drawn(smartArtData),
				// A model that a host passes in does not go through the check of a room.
				fromHost: drawn(linked),
			};
		},
		expected: { own: true, room: {}, fromRoom: [], fromHost: [] },
	},
	{
		name: 'a room stays readable when the formatting of one text is nested without end',
		limits: { ms: 3_000, heapMb: 256 },
		run() {
			const doc = new Y.Doc();
			const room = doc as unknown as YDocLike;
			const shape = (id: string) => ({
				...box,
				id,
				type: 'text',
				text: 'One',
				textSegments: [{ text: 'One', style: { bold: true } }],
			});
			const deck = [{ id: 's1', slideNumber: 1, elements: [shape('a'), shape('b')] }];
			writeSlidesToYDoc(deck as unknown as PptxSlide[], room, factories);
			const elements = doc
				.getArray<Y.Map<Y.Array<Y.Map<Y.Text>>>>(YDOC_SLIDES_KEY)
				.get(0)
				.get('elements')!;
			const deep = `{"a":${'['.repeat(100_000)}${']'.repeat(100_000)}}`;
			elements.get(0).get('textBody')!.format(0, 3, { s: deep });
			const slides = readSlidesFromYDoc(room);
			reconcileSlidesInYDoc(slides, room, factories);
			const read = (at: number) => {
				const { text, textSegments } = slides[0]!.elements[at] as TextPptxElement;
				return { text, bold: textSegments?.[0]?.style?.bold ?? false };
			};
			return [read(0), read(1)];
		},
		expected: [
			{ text: 'One', bold: false },
			{ text: 'One', bold: true },
		],
	},
	{
		name: 'a flood of edit notes from a peer is read in bounded time and does not block later edits',
		limits: { ms: 6_000, heapMb: 256 },
		run() {
			const doc = new Y.Doc();
			const room = doc as unknown as YDocLike;
			// Every row can be any other one, so each merge of two versions compares them all.
			const cellsOf = (row: number) =>
				Array.from({ length: 20 }, (_, column) => ({ text: `r${row}c${column};` }));
			const table = {
				columnWidths: Array.from({ length: 20 }, () => 0.05),
				rows: Array.from({ length: 200 }, (_, row) => ({ cells: cellsOf(row) })),
			};
			const deck = [
				{
					id: 's1',
					slideNumber: 1,
					elements: [{ ...box, id: 't', type: 'table', tableData: table }],
				},
			];
			const slidesOf = (value: unknown) => value as PptxSlide[];
			writeSlidesToYDoc(slidesOf(deck), room, factories);
			const change = (row: number, text: string): void => {
				const slides = structuredClone(readSlidesFromYDoc(room)) as unknown as typeof deck;
				slides[0]!.elements[0]!.tableData.rows[row]!.cells[0]!.text = text;
				reconcileSlidesInYDoc(slidesOf(slides), room, factories);
			};
			change(0, 'first;');
			change(0, 'second;');
			const notes = doc.getMap<{ k: string; n: number }>(YDOC_EDITS_KEY);
			const [start, { k }] = [...notes.entries()].sort(([, a], [, b]) => b.n - a.n)[0]!;
			const slides = doc.getArray<Y.Map<Y.Array<Y.Map<string>>>>(YDOC_SLIDES_KEY);
			const text = slides.get(0).get('elements')!.get(0).get('_td')!;
			const note = (id: string, n: number, p: string, row: number): void => {
				const d = [text.indexOf(`r${row}c5;`), '', 'x'];
				notes.set(id, { k, n, p: [p], d, h: '' } as { k: string; n: number });
			};
			doc.transact(() => {
				// Notes that lead nowhere, a long run of edits, and many made at once to the same table.
				for (let index = 0; index < 5_000; index++) {
					note(`lost${index}`, 1, 'gone', 1);
				}
				for (let index = 0; index < 60; index++) {
					note(`run${index}`, 10 + index, index === 0 ? start : `run${index - 1}`, 2);
				}
				for (let index = 0; index < 60; index++) {
					note(`side${index}`, index === 59 ? 999_999_999 : 100 + index, start, 10 + index);
				}
			});
			for (let round = 0; round < 5; round++) {
				readSlidesFromYDoc(room);
			}
			change(150, 'later');
			const [first] = readSlidesFromYDoc(room) as unknown as typeof deck;
			const said = (row: number, column: number) =>
				first!.elements[0]!.tableData.rows[row]!.cells[column]!.text;
			return {
				run: said(2, 5) === `${'x'.repeat(60)}r2c5;`,
				side: said(10, 5),
				later: said(150, 0),
				isShort: notes.size <= 64,
			};
		},
		expected: { run: true, side: 'xr10c5;', later: 'later', isShort: true },
	},
	{
		name: 'a file only this participant may read is not copied into the room for a peer',
		limits: { ms: 2_000, heapMb: 160 },
		async run() {
			// The peer names a stored file it cannot read, then removes the entry once it was read.
			const id = 'a'.repeat(32);
			const doc = new Y.Doc();
			const room = doc as unknown as YDocLike;
			const entries = doc.getMap(YDOC_MEDIA_KEY);
			configureCollaborationMedia(room, {
				loadMedia: async () => new Uint8Array([1, 2, 3]),
				preferDataUrls: true,
			});
			entries.set(id, { t: 'image/png', r: 'private' });
			const picture = { ...box, id: 'pic-1', type: 'image', imageData: `ooxml-media:${id}` };
			const slide = { id: 's1', slideNumber: 1, elements: [picture] };
			writeSlidesToYDoc([slide as unknown as PptxSlide], room, factories);
			readSlidesFromYDoc(room);
			await new Promise((resolve) => setTimeout(resolve, 20));
			const slides = readSlidesFromYDoc(room);
			const shown = slides[0]?.elements[0] as { imageData?: unknown } | undefined;
			const read = String(shown?.imageData);
			entries.delete(id);
			writeSlidesToYDoc(slides, room, factories);
			await new Promise((resolve) => setTimeout(resolve, 20));
			return { read: read.slice(0, 5), entries: entries.toJSON() };
		},
		expected: {
			read: 'data:',
			entries: { ['a'.repeat(32)]: { t: 'image/png', r: 'private', n: 3 } },
		},
	},
	{
		name: 'an equation a peer puts in the notes is saved without link, relationship or picture',
		limits: { ms: 2_000, heapMb: 160 },
		async run() {
			const run = (properties: object) => ({
				'm:oMath': { 'm:r': { 'a:rPr': properties, 'm:t': 'x' } },
			});
			const markup = [
				run({ '@_i': '1', 'a:latin': { '@_typeface': 'Cambria Math' } }),
				run({ 'a:hlinkClick': { '@_action': 'ppaction://noaction' } }),
				run({ '@_r:id': 'rId1' }),
				run({ 'a:blipFill': { 'a:blip': {} } }),
				{ 'm:x><a:hlinkClick r:id="rId1"/><m:y': '' },
				{ 'p:pic': {} },
			];
			const doc = new Y.Doc();
			const slide = {
				id: 's1',
				slideNumber: 1,
				elements: [],
				notesSegments: markup.map((xml) => ({ text: '[Equation]', style: {}, equationXml: xml })),
			};
			writeSlidesToYDoc([slide as unknown as PptxSlide], doc as unknown as YDocLike, factories);
			const [read] = readSlidesFromYDoc(doc as unknown as YDocLike);
			// The room keeps them all: what one client refuses is not lost for the others.
			const received = read?.notesSegments?.filter((item) => item.equationXml).length;
			const copy = structuredClone(read!);
			const leftOut = await guardSharedContent(new JSZip(), [copy], () => ({}));
			return {
				received,
				saved: copy.notesSegments?.map((item) => item.equationXml ?? null),
				fields: leftOut.map(({ field }) => field).sort(),
			};
		},
		expected: {
			received: 6,
			saved: [
				{
					'm:oMath': {
						'm:r': {
							'a:rPr': { '@_i': '1', 'a:latin': { '@_typeface': 'Cambria Math' } },
							'm:t': 'x',
						},
					},
				},
				...Array.from({ length: 3 }, () => ({
					'm:oMath': { 'm:r': { 'a:rPr': {}, 'm:t': 'x' } },
				})),
				null,
				null,
			],
			fields: ['equation', 'markup'],
		},
	},
	{
		name: 'a macro behind an inherited id or an order mark is not saved from a session',
		limits: { ms: 2_000, heapMb: 160 },
		async run() {
			const action = 'ppaction://macro?name=Run';
			const markup = (link: object) => ({
				...box,
				type: 'shape',
				rawXml: { 'p:nvSpPr': { 'p:cNvPr': link } },
			});
			// Everything but the inherited shapes is a private copy, so it shares no markup with them.
			const plain = () => ({ 'a:hlinkClick': { '@_action': action } });
			const inheritedMarkup = markup(plain());
			const elements = [
				{ ...box, id: 'g', type: 'group', children: [{ ...markup(plain()), id: 'layout-1' }] },
				{ ...inheritedMarkup, id: 'master-1' },
				{ ...inheritedMarkup, id: 'master-2' },
				{ ...markup({ 'a:hlinkClick#pptx-order-1': { '@_action': action } }), id: 's1' },
				{ ...markup({ 'a:hlinkClick': { '@_action#pptx-order-1': action } }), id: 's2' },
			];
			const slide = { id: 's', slideNumber: 1, elements } as unknown as PptxSlide;
			const inherited = JSON.stringify(slide.elements[1]);
			const kept = slide.elements[1];
			await guardSharedContent(new JSZip(), [slide], () => ({}));
			return {
				saved: JSON.stringify(slide).includes('macro'),
				elements: slide.elements.map(({ id }) => id),
				unchanged: JSON.stringify(kept) === inherited,
			};
		},
		expected: { saved: false, elements: ['g', 's1', 's2'], unchanged: true },
	},
	{
		name: 'a layout shape from a room is not written, and a macro stays foreign in a new room',
		limits: { ms: 2_000, heapMb: 160 },
		run() {
			const action = 'ppaction://macro?name=Run';
			const elements = [
				{ ...box, id: 'layout-layout1-1', type: 'shape', name: 'Logo' },
				{ ...box, id: 's1', type: 'shape', actionClick: { action } },
			];
			const theirs = new Y.Doc();
			const slide = { id: 's', rId: 'rId2', slideNumber: 1, elements } as unknown as PptxSlide;
			writeSlidesToYDoc([slide], theirs as unknown as YDocLike, factories);
			const first = new Y.Doc();
			Y.applyUpdate(first, Y.encodeStateAsUpdate(theirs));
			const shown = readSlidesFromYDoc(first as unknown as YDocLike);
			const second = new Y.Doc() as unknown as YDocLike;
			reconcileSlidesInYDoc(shown, second, factories);
			const again = readSlidesFromYDoc(second);
			return {
				saved: SharedPresentationSave.capture(new JSZip(), again)?.slides[0]?.elements.map(
					({ id }) => id,
				),
				mine: originsOf(again)?.isLocal(`action ${action}`),
			};
		},
		expected: { saved: ['s1'], mine: false },
	},
	{
		name: 'a picture address and a gradient inside a table are checked like any other from a room',
		limits: { ms: 2_000, heapMb: 160 },
		run() {
			const style = {
				fillMode: 'image',
				backgroundImageFillData: 'data:image/png;base64,AA=="), url("https://pictures.test/a.png',
				gradientFillCss: 'url(https://pictures.test/a.png)',
				backgroundColor: '#112233',
			};
			const rows = [{ height: 10, cells: [{ text: 'a', style }] }];
			const [table] = received([
				{ ...box, id: 't', type: 'table', tableData: { columnWidths: [1], rows } },
			]);
			return (table?.tableData as { rows: typeof rows } | undefined)?.rows[0]?.cells[0]?.style;
		},
		expected: { fillMode: 'image', backgroundColor: '#112233' },
	},
	{
		name: 'a shared type in place of a plain value is left out without being followed',
		limits: { ms: 2_000, heapMb: 160 },
		run() {
			const doc = new Y.Doc();
			const room = doc as unknown as YDocLike;
			const elements = [{ ...box, id: 's1', type: 'shape', name: 'Logo' }];
			const slide = { id: 's', rId: 'rId2', slideNumber: 1, elements } as unknown as PptxSlide;
			writeSlidesToYDoc([slide], room, factories);
			const shared = doc.getArray<Y.Map<unknown>>(YDOC_SLIDES_KEY).get(0);
			const [shape] = (shared.get('elements') as Y.Array<Y.Map<unknown>>).toArray();
			const inner = new Y.Map<unknown>();
			shape!.set('altText', inner);
			for (let index = 0; index < 200; index++) inner.set(`k${index}`, new Y.Map());
			const [read] = readSlidesFromYDoc(room);
			const element = read?.elements[0] as unknown as Record<string, unknown>;
			return {
				name: element.name,
				altText: element.altText ?? null,
				// The model has to be one that can be written as text, for undo and autosave.
				isPlain: JSON.stringify(read).length < 2_000,
			};
		},
		expected: { name: 'Logo', altText: null, isPlain: true },
	},
	{
		name: 'a box and a size from a room are numbers, so a style written from them is one value',
		limits: { ms: 2_000, heapMb: 160 },
		run() {
			const text = '0deg);color:red';
			const shapeStyle = { strokeWidth: text, shadowBlur: 4 };
			const [shape] = received([
				{ ...box, id: 's1', type: 'shape', x: text, y: 3, rotation: text, shapeStyle },
			]);
			return {
				place: [shape?.x, shape?.y],
				rotation: shape?.rotation ?? null,
				shapeStyle: shape?.shapeStyle,
			};
		},
		expected: { place: [0, 3], rotation: null, shapeStyle: { shadowBlur: 4 } },
	},
	{
		name: 'a value a peer spoils and takes out again leaves the deck readable',
		limits: { ms: 2_000, heapMb: 160 },
		run() {
			/** Whether another change of the peer, on which the last one waits, never arrives. */
			const idsRead = (isLate: boolean) => {
				const peer = new Y.Doc();
				const elements = [
					{ ...box, id: 't', type: 'table', tableData: { columnWidths: [1], rows: [] } },
					{ ...box, id: 'g', type: 'group', children: [] },
				];
				const slide = { id: 's', rId: 'rId2', slideNumber: 1, elements } as unknown as PptxSlide;
				reconcileSlidesInYDoc([slide], peer as unknown as YDocLike, factories);
				const receiver = new Y.Doc();
				Y.applyUpdate(receiver, Y.encodeStateAsUpdate(peer));
				const sent: Uint8Array[] = [];
				peer.on('update', (update: Uint8Array) => sent.push(update));
				const shared = peer.getArray<Y.Map<unknown>>(YDOC_SLIDES_KEY).get(0);
				const [table, group] = (shared.get('elements') as Y.Array<Y.Map<unknown>>).toArray();
				const change = (edit: (map: Y.Map<unknown>, key: string) => void) =>
					peer.transact(() => {
						edit(table!, '_td');
						edit(group!, '_ch');
					});
				change((map, key) => map.set(key, '{bad'));
				change((map) => map.set('altText', 'first'));
				change((map, key) => {
					map.set('altText', 'second');
					map.delete(key);
				});
				const read = () =>
					readSlidesFromYDoc(receiver as unknown as YDocLike)[0]?.elements.map(({ id }) => id);
				Y.applyUpdate(receiver, sent[0]!);
				read();
				(isLate ? [2] : [1, 2]).forEach((at) => Y.applyUpdate(receiver, sent[at]!));
				return read();
			};
			return { all: idsRead(false), late: idsRead(true) };
		},
		expected: { all: ['t', 'g'], late: ['t', 'g'] },
	},
	{
		name: 'the parts a pasted element brings replace no part and are only of known kinds',
		limits: { ms: 12_000, heapMb: 256 },
		async run() {
			const { handler, data, createSlide } = await PresentationBuilder.create();
			data.slides.push(createSlide('Blank').build());
			const types = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
			const space = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"';
			const master = 'ppt/slideMasters/slideMaster1.xml';
			const bring = (part: string, kind: string, xml: string) =>
				[
					{ v: 1, relations: [{ id: 'rId1', type: types + kind, part }], links: [] },
					{ part, type: types + kind, data: btoa(xml) },
				]
					.map((line) => JSON.stringify(line))
					.join('\n');
			const texts = [
				bring('ppt/presentation.xml', 'chart', `<c:chartSpace ${space}><c:chart/></c:chartSpace>`),
				bring(master, 'slideMaster', '<other/>'),
				bring('a.xml', 'chart', `<!DOCTYPE a [<!ENTITY b "c">]><c:chartSpace ${space}/>`),
				bring('b.xml', 'chart', '<other/>'),
				'{"v":1,"relations":[',
			];
			const elements = texts.map((carriedParts, index) => ({
				...box,
				id: `chart-${index}`,
				type: 'chart',
				carriedParts,
				relationshipSourcePath: 'carried/0123456789abcdef/source.xml',
				rawXml: { 'a:graphic': { 'a:graphicData': { 'c:chart': { '@_r:id': 'rId1' } } } },
				chartData: {
					chartType: 'bar',
					categories: ['A'],
					series: [{ name: 'S', values: [1] }],
					chartRelationshipId: 'rId1',
				},
			}));
			data.slides[0]!.elements.push(...(elements as unknown as PptxSlide['elements']));
			const zip = await JSZip.loadAsync(await handler.save(data.slides));
			const read = async (part: string) => (await zip.file(part)?.async('string')) ?? '';
			const parts = await Promise.all(
				Object.keys(zip.files)
					.filter((name) => name.endsWith('.xml'))
					.map(read),
			);
			const slide = await read('ppt/slides/slide1.xml');
			const rels = await read('ppt/slides/_rels/slide1.xml.rels');
			const ids = [...slide.matchAll(/\sr:id="([^"]+)"/gu)].map(([, id]) => id);
			return {
				presentation: (await read('ppt/presentation.xml')).includes('<p:presentation'),
				master: (await read(master)).includes('<p:sldMaster'),
				typed: parts.some((xml) => xml.includes('<!DOCTYPE')),
				other: parts.some((xml) => xml.includes('<other')),
				named: ids.every((id) => rels.includes(`Id="${id}"`)),
			};
		},
		expected: { presentation: true, master: true, typed: false, other: false, named: true },
	},
	{
		name: 'the original parts of an object from a peer bring no macros and no address outside the web',
		limits: { ms: 2_000, heapMb: 128 },
		async run() {
			const types = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
			const digest = 'a'.repeat(32);
			const source = 'ppt/slides/slide1.xml';
			const names = ['ppt/charts/chart1.xml', '../../outside/book.xlsx'];
			const chart = `${types}/chart`;
			const book = `${types}/package`;
			const targets = ['https://example.com/', 'file:///C:/other.xlsx', '\\\\server\\share'];
			const text = writeCarried(
				{
					v: 1,
					relations: [{ id: 'rId1', type: chart, part: 'p0.xml' }],
					links: targets.map((target, at) => ({
						from: 'p0.xml',
						id: `rId${at + 5}`,
						type: `${types}/hyperlink`,
						target,
					})),
				},
				[
					{
						part: 'p0.xml',
						type: chart,
						data: btoa('<chartSpace/>'),
						relations: [{ id: 'rId1', type: book, part: 'p1.xlsx' }],
					},
					{ part: 'p1.xlsx', type: book, data: btoa('PK xl/vbaProject.bin') },
				],
			);
			const element = {
				...box,
				id: 'chart',
				type: 'chart',
				relationshipSourcePath: source,
				rawXml: { 'a:graphic': { 'c:chart': { '@_r:id': 'rId2' } } },
			} as unknown as PptxElement;
			const state = await completeElement(element, {
				manifest: () => ({
					parts: new Map([['rId2', { type: chart, digest, names }]]),
					links: new Map(),
					slides: new Set(),
				}),
				own: () => Promise.resolve(undefined),
				has: () => false,
				ownText: () => Promise.resolve(undefined),
				roomText: () => text,
				resolve: () => undefined,
			});
			const read = readCarried(element.carriedParts);
			return {
				state,
				parts: [...(read?.parts.keys() ?? [])],
				links: read?.header.links.map(({ target }) => target),
			};
		},
		expected: {
			state: 'incomplete',
			parts: ['ppt/charts/chart1.xml'],
			links: ['https://example.com/'],
		},
	},
	{
		name: 'an embedded file whose macros have another name, and a part exchanged by a peer, are refused',
		limits: { ms: 1_000, heapMb: 64 },
		run() {
			const book = (type: string, encode = strToU8) =>
				zipSync({
					'[Content_Types].xml': encode(`<Override PartName="/xl/a" ContentType="${type}"/>`),
				});
			const wide = (text: string) =>
				Uint8Array.from([...text].flatMap((c) => [c.charCodeAt(0), 0]));
			const macros = [
				book('application/vnd.ms-office.vbaProject'),
				book('application/vnd.ms-excel.sheet.macroEnabled.main+xml', wide),
				book('application/xml'),
			].map((bytes) => hasMacros('book.xlsx', bytes));

			const type = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart';
			// Length and CRC-32 of `<chartSpace/>`.
			const description = JSON.stringify([['chart', 'xml', '13 3870889042', []]]);
			const text = (data: string) =>
				`${description}\n${writeCarried(
					{ v: 1, relations: [{ id: 'r', type, part: 'p0.xml' }], links: [] },
					[{ part: 'p0.xml', type, data: btoa(data) }],
				)}`;
			const digest = digestOf(description).slice(0, 32);
			const taken = ['<chartSpace/>', '<userShapes/>'].map(
				(data) => checkedText(digest, text(data)) !== undefined,
			);
			return {
				macros,
				taken,
				other: checkedText('b'.repeat(32), text('<chartSpace/>')) === undefined,
			};
		},
		expected: { macros: [true, true, false], taken: [true, false], other: true },
	},
	{
		name: 'a number from a peer that no file could state never decides how much is drawn',
		limits: { ms: 2_000, heapMb: 160 },
		run() {
			const bulletInfo = {
				autoNumType: 'hebrew2Minus',
				autoNumStartAt: 1e300,
				paragraphIndex: 0,
			};
			const [element] = received([
				{
					...box,
					id: 'list',
					type: 'text',
					width: 1e300,
					shapeStyle: { strokeWidth: 1e300 },
					textSegments: [{ text: 'a', style: {}, bulletInfo }],
				},
			]);
			const segment = (element?.textSegments as TextSegment[] | undefined)?.[0];
			return {
				width: element?.width,
				strokeWidth:
					(element?.shapeStyle as { strokeWidth?: number } | undefined)?.strokeWidth ?? null,
				startAt: segment?.bulletInfo?.autoNumStartAt ?? null,
				// The label holds without the room's check too: a file states the same number.
				longest: formatAutoNumberMarker(bulletInfo.autoNumType, bulletInfo.autoNumStartAt).length,
			};
		},
		expected: { width: 0, strokeWidth: null, startAt: null, longest: 5_001 },
	},
	{
		name: 'an effect graph from a peer that would hold the painter for seconds is not painted',
		limits: { ms: 1_000, heapMb: 128 },
		run() {
			type Graph = Parameters<typeof planEffectGraph>[0];
			const chain = (count: number, step: object) => [
				{ kind: 'source' },
				...Array.from({ length: count }, (_, input) => ({ ...step, input })),
			];
			const painted = (steps: object[], size = 200) =>
				planEffectGraph({ steps, output: steps.length - 1 } as Graph, {
					width: size,
					height: size,
				}) !== undefined;
			const layers = Array.from({ length: 2_770 }, () => ({ image: 0, blend: 'mult' }));
			return {
				ordinary: painted(chain(2, { kind: 'blur', deviation: 4 })),
				blurs: painted(chain(61, { kind: 'blur', deviation: 1 })),
				hugeBlurs: painted(chain(3, { kind: 'blur', deviation: 1e12 })),
				// Each of the copies that grow a silhouette paints the silhouette before it again.
				glowsOfGlows: painted(chain(3, { kind: 'grow', radius: 5 })),
				blends: painted([{ kind: 'source' }, { kind: 'composite', layers }]),
				huge: painted(chain(1, { kind: 'blur', deviation: 4 }), 1e6),
			};
		},
		expected: {
			ordinary: true,
			blurs: false,
			hugeBlurs: false,
			glowsOfGlows: false,
			blends: false,
			huge: false,
		},
	},
	{
		name: 'layouts of a room fill an open deck only up to a limit, whatever they unpack to',
		limits: { ms: 15_000, heapMb: 512 },
		async run() {
			const COUNT = 10;
			// As browsers have it; without it this case is mostly about writing base64.
			const bytes = Uint8Array.prototype as Uint8Array & { toBase64?: () => string };
			const isNative = bytes.toBase64 !== undefined;
			bytes.toBase64 ??= function (this: Uint8Array) {
				return Buffer.from(this.buffer, this.byteOffset, this.byteLength).toString('base64');
			};
			const types = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
			const layoutOf = (index: number) => `ppt/slideLayouts/slideLayout${index}.xml`;
			const made = await PresentationBuilder.create();
			const zip = await JSZip.loadAsync(await made.handler.save(made.data.slides));
			made.handler.dispose();
			const layout = await zip.file(layoutOf(1))!.async('string');
			const rels = await zip.file('ppt/slideLayouts/_rels/slideLayout1.xml.rels')!.async('string');
			const shape =
				'<p:pic><p:nvPicPr><p:cNvPr id="990" name=""/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId90"/></p:blipFill><p:spPr/></p:pic></p:spTree>';
			zip.file(layoutOf(1), layout.replace('</p:spTree>', shape));
			zip.file(
				'ppt/slideLayouts/_rels/slideLayout1.xml.rels',
				rels.replace(
					'</Relationships>',
					`<Relationship Id="rId90" Type="${types}/image" Target="../media/a.png"/></Relationships>`,
				),
			);
			const sender = new PptxHandler();
			zip.file('ppt/media/a.png', new Uint8Array(1));
			await sender.load(await zip.generateAsync({ type: 'arraybuffer' }));
			const source = sender.copySource()!;

			// Some kilobytes each, and 8 MB in the file of whoever takes them.
			const doc = new Y.Doc();
			const parts = doc.getMap('pptx:parts');
			const slides: PptxSlide[] = [];
			for (let index = 0; index < COUNT; index += 1) {
				const picture = new JSZip().file('a', new Uint8Array(8_000_000 + index)).file('a')!;
				const files = { ...source.files, 'ppt/media/a.png': picture };
				const texts = (await layoutTexts(new SourceFile({ ...source, files }), layoutOf(1)))!;
				const path = `ppt/slideLayouts/x${index}.xml`;
				const ids = [[texts.layout, texts.master]];
				parts.set(`l:${path}`, JSON.stringify({ v: 1, ids }));
				parts.set(`c:${texts.layout}`, packPart(texts.layoutText));
				parts.set(`c:${texts.master}`, packPart(texts.masterText));
				slides.push({
					id: `s${index}`,
					rId: '',
					slideNumber: index + 1,
					elements: [],
					layoutPath: path,
				});
			}
			sender.dispose();
			writeSlidesToYDoc(slides, doc as unknown as YDocLike, factories);

			const { handler } = await PresentationBuilder.create();
			const taken = () =>
				Object.keys(handler.copySource()!.files).filter((name) => name.includes('/media/')).length;
			const leave = attachRoomParts(doc as unknown as YDocLike, {
				source: () => handler.copySource(),
				mayWrite: true,
				addLayout: (texts) => handler.addSharedLayout(texts),
			});
			const settle = async (): Promise<number> => {
				for (let before = -1, now = 0; ; before = now, now = taken()) {
					if (now > 0 && now === before) return now;
					await new Promise((resolve) => setTimeout(resolve, 1000));
				}
			};
			const count = await settle();
			leave();
			doc.destroy();
			handler.dispose();
			if (!isNative) delete bytes.toBase64;
			return { isSomeTaken: count > 0, isLimited: count < COUNT };
		},
		expected: { isSomeTaken: true, isLimited: true },
	},
	{
		name: 'a layout PowerPoint would refuse does not get from a room into the file of another person',
		limits: { ms: 10_000, heapMb: 192 },
		async run() {
			const layout = 'ppt/slideLayouts/slideLayout1.xml';
			const made = await PresentationBuilder.create();
			const bytes = await made.handler.save(made.data.slides);
			made.handler.dispose();
			const placed: boolean[] = [];
			for (const markup of [
				'',
				'<p:bogus/>',
				'<p:sp><p:nvSpPr><p:cNvPr id="x"/></p:nvSpPr></p:sp>',
			]) {
				const zip = await JSZip.loadAsync(bytes);
				const xml = await zip.file(layout)!.async('string');
				// Another layout in each case, or the file would have it.
				const changed = xml.replace(/(<p:cSld)[^>]*/u, '$1 name="Sent"');
				zip.file(layout, changed.replace('</p:spTree>', `${markup}</p:spTree>`));
				const source = createCopySource({
					zip,
					removed: new Map(),
					pictures: new Map(),
					charts: new Map(),
				});
				const texts = (await layoutTexts(new SourceFile(source), layout))!;
				const target = await JSZip.loadAsync(bytes);
				placed.push((await placeSharedLayout(target, texts)) !== undefined);
			}
			return placed;
		},
		expected: [true, false, false],
	},
];
