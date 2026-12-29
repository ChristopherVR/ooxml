/** Every layout Convert to SmartArt offers draws every item readably, before and after a save. */
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../../PptxHandler';
import type { PptxSmartArtData, SmartArtPptxElement } from '../../types';
import { relayoutSmartArt } from '../smartart-relayout';
import { listBuiltinSmartArtLayouts } from './index';
import { diagramFaults } from './text-layout-check';
import { listTextSmartArtLayouts, UNLIKE_POWERPOINT } from './text-layout-offer';
import { textSmartArtData } from './text-layout';

const FRAME = { width: 640, height: 360 };
const TEXTS = {
	'four items': ['Discover', 'Design', 'Build', 'Launch'].map((text) => ({ text, level: 0 })),
	'two levels': [
		{ text: 'Discover', level: 0 },
		{ text: 'Interview', level: 1 },
		{ text: 'Survey', level: 1 },
		{ text: 'Design', level: 0 },
		{ text: 'Sketch', level: 1 },
		{ text: 'Build', level: 0 },
		{ text: 'Code', level: 1 },
	],
};
type Paragraphs = (typeof TEXTS)['two levels'];

function laidOut(paragraphs: Paragraphs, layoutId: string): PptxSmartArtData {
	const data = textSmartArtData(paragraphs, layoutId, 'x')!;
	return { ...data, drawingShapes: relayoutSmartArt(data, FRAME.width, FRAME.height) };
}
const faultsOf = (data: PptxSmartArtData, paragraphs: Paragraphs): string[] =>
	diagramFaults(
		data.drawingShapes ?? [],
		paragraphs.map(({ text }) => text),
		FRAME,
	);

describe('layouts offered by Convert to SmartArt', () => {
	it('are exactly the ones that draw flat and two-level text well', () => {
		const good = listBuiltinSmartArtLayouts().filter(
			({ id, title }) =>
				!UNLIKE_POWERPOINT.has(title.trim()) &&
				Object.values(TEXTS).every((text) => faultsOf(laidOut(text, id), text).length === 0),
		);
		expect(listTextSmartArtLayouts().map(({ title }) => title)).toEqual(
			good.map(({ title }) => title),
		);
	}, 60_000);

	it.each(Object.entries(TEXTS))(
		'draw %s the same after a save',
		async (_name, text) => {
			const { handler, createSlide } = await PptxHandler.create({ title: 'Convert' });
			const offered = listTextSmartArtLayouts();
			const slides = offered.map(({ id }, index) => {
				const slide = createSlide('Blank').build();
				slide.elements.push({
					type: 'smartArt',
					id: `sa-${index}`,
					name: 'SmartArt',
					x: 0,
					y: 0,
					...FRAME,
					smartArtData: laidOut(text, id),
				} as SmartArtPptxElement);
				return slide;
			});
			const bytes = await handler.save(slides);
			const loaded = await new PptxHandler().load(bytes.slice().buffer as ArrayBuffer);
			const faults = loaded.slides.flatMap((slide, index) => {
				const element = slide.elements.find((entry) => entry.type === 'smartArt');
				return faultsOf((element as SmartArtPptxElement).smartArtData!, text).map(
					(fault) => `${offered[index]!.title}: ${fault}`,
				);
			});
			expect(loaded.slides).toHaveLength(offered.length);
			expect(faults).toEqual([]);
		},
		120_000,
	);
});
