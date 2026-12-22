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
import { PptxHandler } from '../../core/PptxHandler';
import type { PptxElement, PptxSlide } from '../../core/types';
import { cloneSlide } from '../../core/utils/clone-utils';
import { shareModel } from '../../core/utils/shared-model';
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
	const { slides } = await handler.load(bytes.slice().buffer as ArrayBuffer);
	return { handler, slides };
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
});
