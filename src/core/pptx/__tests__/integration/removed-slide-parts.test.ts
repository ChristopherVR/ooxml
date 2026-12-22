import { readFileSync } from 'node:fs';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { findSharedOwnedParts } from '../../../opc/part-ownership';
import {
	parseRelationships,
	relationshipsPartFor,
	resolvePartPath,
} from '../../../opc/relationships';
import { PresentationBuilder } from '../../core/builders/sdk/PresentationBuilder';
import { renameLayout } from '../../core/builders/sdk/master-layout-crud';
import { PptxHandler } from '../../core/PptxHandler';
import type { PptxElement, PptxSlide } from '../../core/types';
import { cloneSlide } from '../../core/utils/clone-utils';
import { shareModel } from '../../core/utils/shared-model';
import { markSlideOrigin } from '../../core/utils/slide-part-mark';
import { createSlidePaste } from '../../editor/render/slide-operations';
import { buildSaveSlides } from '../../editor/render/template-editing';

/** A deleted slide comes back with everything its part pointed at, whatever was saved meanwhile. */
const fixture = (name: string) =>
	new Uint8Array(readFileSync(new URL(`../fixtures/${name}`, import.meta.url)));

async function builtDeck(): Promise<Uint8Array> {
	const { handler, data, createSlide } = await PresentationBuilder.create();
	const slide = createSlide('Blank')
		.addText([{ text: 'Linked', style: { link: { url: 'https://example.com/' } } }])
		.addChart('bar', { categories: ['A', 'B'], series: [{ name: 'S', values: [1, 2] }] })
		.build();
	slide.notes = 'Spoken';
	slide.comments = [{ id: 'c1', text: 'Look', author: 'A', x: 0, y: 0 }];
	data.slides.push(createSlide('Blank').addText('First').build(), slide);
	return handler.save(data.slides);
}

const DECKS = {
	'a chart, a hyperlink, notes and a comment': [builtDeck, 1],
	'an OLE object': [async () => fixture('e2e/ole-embed.pptx'), 0],
	media: [async () => fixture('media-start-modes.pptx'), 1],
	SmartArt: [async () => fixture('e2e/smartart-build-reveal.pptx'), 0],
} as const;

const blank = (id: string): PptxSlide => ({ id, rId: '', slideNumber: 1, elements: [] });
const inRoom = (slides: readonly PptxSlide[]) =>
	slides.map((slide) => shareModel(cloneSlide(slide)));

async function open(bytes: Uint8Array) {
	const handler = new PptxHandler();
	const data = await handler.load(bytes.slice().buffer as ArrayBuffer);
	return { handler, data, slides: data.slides };
}

function describeElement(element: PptxElement): unknown {
	return {
		type: element.type,
		text: 'text' in element ? element.text : undefined,
		links:
			'textSegments' in element
				? element.textSegments?.map(({ style }) => style.hyperlink)
				: undefined,
		series: element.type === 'chart' ? element.chartData?.series.map((s) => s.values) : undefined,
		nodes:
			element.type === 'smartArt' ? element.smartArtData?.nodes.map(({ text }) => text) : undefined,
		children: element.type === 'group' ? element.children.map(describeElement) : undefined,
	};
}

/** Every slide as it reads, and the types of what its part reaches; throws for a missing part. */
async function contents(bytes: Uint8Array) {
	const zip = await JSZip.loadAsync(bytes);
	expect(await findSharedOwnedParts(zip)).toEqual([]);
	const { slides } = await open(bytes);
	return Promise.all(
		slides.map(async ({ id, notes, comments, elements }) => {
			const relationships = parseRelationships(
				await zip.file(relationshipsPartFor(id))!.async('string'),
			);
			const types = [...relationships.values()].map(({ type, target, mode }) => {
				if (mode !== 'External') expect(zip.file(resolvePartPath(id, target)), target).toBeTruthy();
				return type.slice(type.lastIndexOf('/') + 1);
			});
			return {
				notes: notes ?? '',
				comments: comments?.map(({ text }) => text) ?? [],
				elements: elements.map(describeElement),
				types: types.sort(),
			};
		}),
	);
}

describe.each(Object.entries(DECKS))('a deleted slide with %s', (_name, [deck, index]) => {
	it.each(['alone', 'in a shared session'])('comes back whole after a save, %s', async (where) => {
		const { handler, slides } = await open(await deck());
		const other = blank('other-slide');
		const all = [...slides, other];
		const rest = all.filter((_, position) => position !== index);
		const save = (list: PptxSlide[]) => handler.save(where === 'alone' ? list : inRoom(list));
		const before = await contents(await save(all));
		await save(rest);
		await save(rest);
		expect(await contents(await save(all))).toEqual(before);
		// And stays whole: a failed copy would throw in every later save.
		expect(await contents(await save(all))).toEqual(before);
	});

	it.each(['alone', 'in a shared session'])(
		'shares nothing with a slide added meanwhile, %s',
		async (where) => {
			const { handler, slides } = await open(await deck());
			const save = (list: PptxSlide[]) => handler.save(where === 'alone' ? list : inRoom(list));
			const deleted = slides[index]!;
			const kept = blank('kept-slide');
			const [before] = (await contents(await save([deleted, kept]))) as [unknown];
			await save([kept]);
			const added: PptxSlide = {
				...blank('added-slide'),
				notes: 'New notes',
				comments: [{ id: 'c2', text: 'New comment', author: 'B', x: 0, y: 0 }],
			};
			await save([kept, added]);
			const after = await contents(await save([deleted, kept, added]));
			expect(after).toHaveLength(3);
			expect(after[0]).toEqual(before);
			expect(after[2]).toMatchObject({ notes: 'New notes', comments: ['New comment'] });
		},
	);
});

describe('a shared session', () => {
	it('brings a deleted slide back into its section', async () => {
		const { handler, slides } = await open(await builtDeck());
		const id = '{6B1E1E9A-0B6C-4B0D-9D3E-0C2A54B7A001}';
		const sections = [{ id, name: 'All', slideIds: ['256', '257'] }];
		const save = async (deck: PptxSlide[]) => {
			const zip = await JSZip.loadAsync(await handler.save(inRoom(deck), { sections }));
			const xml = await zip.file('ppt/presentation.xml')!.async('string');
			return [...xml.matchAll(/<p14:sldId\b[^>]*id="([^"]+)"/gu)].map(([, value]) => value);
		};
		expect(await save(slides)).toEqual(['256', '257']);
		expect(await save([slides[0]!])).toEqual(['256']);
		expect(await save(slides)).toEqual(['256', '257']);
	});

	it('goes on after a master command', async () => {
		const { handler, slides, data } = await open(await builtDeck());
		const pasted = createSlidePaste([slides[1]!], 1).copies[0]!;
		const all = [...slides, pasted];
		const before = await contents(await handler.save(inRoom(all)));
		const names = async (bytes: Uint8Array) =>
			Object.keys((await JSZip.loadAsync(bytes)).files).sort();
		const parts = await names(await handler.save(inRoom(all)));
		const rename = async (from: PptxHandler, deck: PptxSlide[]) => {
			const layout = data.slideMasters![0]!.layouts![0]!;
			const result = await renameLayout(
				from,
				{ ...data, slides: inRoom(deck) },
				layout.path,
				'Renamed',
			);
			if (!result.ok) throw new Error(result.reason);
			return result.handler;
		};
		// A slide added in the session keeps its part and its chart.
		const second = await rename(handler, all);
		expect(await names(await second.save(inRoom(all)))).toEqual(parts);
		// A slide deleted before the command comes back whole after it.
		await second.save(inRoom([slides[0]!, pasted]));
		const third = await rename(second, [slides[0]!, pasted]);
		expect(await contents(await third.save(inRoom(all)))).toEqual(before);
	});
});

describe('slides saved as copies with their template shapes', () => {
	it('get what the save gave the copy', async () => {
		const { handler, slides } = await open(await builtDeck());
		const pasted = createSlidePaste([slides[1]!], 1).copies[0]!;
		const template = {
			id: 'layout-1',
			type: 'shape',
			x: 0,
			y: 0,
			width: 9,
			height: 9,
		} as PptxElement;
		const templates = { [pasted.id]: [template] };
		const deck = [...slides, pasted];
		const names = async () => {
			const bytes = await handler.save(buildSaveSlides(deck, templates));
			return Object.keys((await JSZip.loadAsync(bytes)).files).sort();
		};
		const { id } = pasted;
		const first = await names();
		expect(pasted).toMatchObject({ id, rId: expect.stringMatching(/^rId\d+$/u) });
		expect(pasted.elements.map((element) => element.id)).not.toContain(template.id);
		const { rId } = pasted;
		// No second copy of the slide, its chart or its workbook, however often it is saved.
		expect(await names()).toEqual(first);
		expect(await names()).toEqual(first);
		expect(pasted.rId).toBe(rId);
	});

	it('get it through a copy of the copy, also while other text is typed', async () => {
		const { handler, slides } = await open(await builtDeck());
		const pasted = createSlidePaste([slides[1]!], 1).copies[0]!;
		const save = async () => {
			const typed = pasted.elements.map((element) =>
				element.type === 'text' ? { ...element, text: `${element.text}!` } : element,
			);
			const copy = markSlideOrigin({ ...pasted, elements: typed }, pasted);
			const bytes = await handler.save([...slides, markSlideOrigin({ ...copy, guides: [] }, copy)]);
			return Object.keys((await JSZip.loadAsync(bytes)).files).sort();
		};
		const first = await save();
		expect(pasted.rId).toMatch(/^rId\d+$/u);
		expect(await save()).toEqual(first);
		expect(await save()).toEqual(first);
		expect(pasted.elements.some((el) => el.type === 'text' && el.text?.endsWith('!'))).toBe(false);
	});
});
