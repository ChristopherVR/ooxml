import type { PptxElement } from 'ooxml-core/pptx';
import type { DesignInput } from 'ooxml-core/pptx/designer';
import { listTextSmartArtLayouts } from 'ooxml-core/pptx/smartart-layouts';
import { expect, it } from 'vitest';

import { findDesignIdeas } from './designer-ideas';

const lines = ['Water and lunch', 'A map of the coast', 'Shoes for wet rocks'];
const box = { x: 80, y: 60, width: 1100, height: 100 };
const list = {
	id: 'list',
	type: 'text',
	...box,
	y: 200,
	height: 400,
	placeholderType: 'body',
	text: lines.join('\n'),
	textStyle: { fontSize: 24, fontFamily: 'Calibri' },
	textSegments: lines.flatMap((text, index) => [
		...(index > 0 ? [{ text: '\n', style: {}, isParagraphBreak: true }] : []),
		{ text, style: { fontSize: 24, fontFamily: 'Calibri' } },
	]),
} as unknown as PptxElement;
const title = {
	...list,
	id: 'title',
	...box,
	placeholderType: 'title',
	text: 'What to bring',
	textSegments: [{ text: 'What to bring', style: { fontSize: 40, fontFamily: 'Calibri' } }],
} as unknown as PptxElement;
const input: DesignInput = {
	slide: { elements: [title, list] },
	width: 1280,
	height: 720,
	themeColorMap: { accent1: '4472C4', lt1: 'FFFFFF', dk1: '000000', bg1: 'FFFFFF', tx1: '000000' },
};
const plan = (layoutId: string) => ({
	family: 'provider',
	variant: 'diagram',
	place: [
		{ elementId: 'title', ...box },
		{ elementId: 'list', x: 80, y: 200, width: 1100, height: 440 },
	],
	smartArt: { elementId: 'list', layoutId },
});
const find = (layoutId: string) =>
	findDesignIdeas(input, new AbortController().signal, [plan(layoutId)]);

it('turns the list into the diagram a provider names, if that shows all of its lines', async () => {
	const [layout] = listTextSmartArtLayouts();
	const { ideas } = await find(layout!.id);
	expect(ideas.map(({ elements }) => elements.map(({ type }) => type))).toEqual([
		['text', 'smartArt'],
	]);
	expect(await find('urn:unknown')).toEqual({ ideas: [], reason: 'noFit' });
	expect(await find('urn:microsoft.com/office/officeart/2005/8/layout/gear1')).toEqual({
		ideas: [],
		reason: 'noFit',
	});
});
