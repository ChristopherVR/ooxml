import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../../core/PptxHandler';
import type { GroupPptxElement, PptxElement } from '../../core/types';
import { groupElements } from '../../core/utils/group-ops';

const DECK = resolve(__dirname, '../fixtures/e2e/animation-after-effect.pptx');
const link = (host: string) => ({ url: `https://${host}.example/` });

async function open(bytes: Uint8Array) {
	const handler = new PptxHandler();
	const { slides } = await handler.load(bytes.slice().buffer);
	return { handler, slides, slide: slides[0]! };
}
const openDeck = () => open(new Uint8Array(readFileSync(DECK)));

const slideXml = async (bytes: Uint8Array) =>
	(await JSZip.loadAsync(bytes)).file('ppt/slides/slide1.xml')!.async('string');

const groupsOf = (elements: readonly PptxElement[]): GroupPptxElement[] =>
	elements.flatMap((element) =>
		element.type === 'group' ? [element, ...groupsOf(element.children)] : [],
	);

describe('links of shapes in a saved file', () => {
	it('writes a link that is new before the extensions PowerPoint gives every shape', async () => {
		const { handler, slides, slide } = await openDeck();
		const [shape] = slide.elements;
		shape!.actionHover = link('hover');
		shape!.actionClick = link('click');
		const xml = await slideXml(await handler.save(slides));
		const start = xml.indexOf('<a:hlinkClick');
		const properties = xml.slice(start, xml.indexOf('</p:cNvPr>', start));
		expect(
			[...properties.matchAll(/<a:(hlinkClick|hlinkHover|extLst)\b/gu)].map(([, name]) => name),
		).toEqual(['hlinkClick', 'hlinkHover', 'extLst']);
	});

	it('keeps, changes and removes the links of a group and of a group in it', async () => {
		const { handler, slide, slides } = await openDeck();
		const box = { x: 0, y: 0, width: 40, height: 20 };
		const shapes = ['a', 'b', 'c'].map((id, index) => ({
			...box,
			id,
			x: index * 60,
			type: 'shape' as const,
			shapeType: 'rect',
		}));
		const inner = groupElements(shapes as PptxElement[], ['a', 'b'], 'inner').elements;
		const outer = groupElements(inner, ['inner', 'c'], 'outer').elements;
		slide.elements = [...slide.elements, ...outer];
		for (const [index, item] of groupsOf(slide.elements).entries())
			item.actionClick = link(`group${index}`);

		const saved = await open(await handler.save(slides));
		const loaded = groupsOf(saved.slide.elements);
		expect(loaded.map(({ actionClick }) => actionClick?.url)).toEqual([
			'https://group0.example/',
			'https://group1.example/',
		]);

		loaded[0]!.actionClick = link('changed');
		delete loaded[1]!.actionClick;
		const again = await open(await saved.handler.save(saved.slides));
		expect(groupsOf(again.slide.elements).map(({ actionClick }) => actionClick?.url)).toEqual([
			'https://changed.example/',
			undefined,
		]);
	});
});
