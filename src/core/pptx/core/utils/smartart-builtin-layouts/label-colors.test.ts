/** The colours of panels and text boxes: the diagram's definition first, then the deck's theme. */
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../../PptxHandler';
import type { PptxSmartArtData, SmartArtPptxElement } from '../../types';
import { relayoutSmartArt } from '../smartart-relayout';
import { listBuiltinSmartArtLayouts } from './index';
import { textSmartArtData } from './text-layout';

const FRAME = { width: 640, height: 360 };
const LIGHT = '#1E1E1E';

/** An item with one below it, whose words stand in a panel (`conFgAcc1`). */
function boxList(): PptxSmartArtData {
	const { id } = listBuiltinSmartArtLayouts().find(({ title }) => title === 'Vertical Box List')!;
	const items = [
		{ text: 'Item', level: 0 },
		{ text: 'Detail', level: 1 },
	];
	return textSmartArtData(items, id, 'x')!;
}
function panel(data: PptxSmartArtData, theme?: Record<string, string>) {
	const shapes = relayoutSmartArt(data, FRAME.width, FRAME.height, theme);
	return shapes.find(({ styleLabel }) => styleLabel === 'conFgAcc1')!;
}

describe('the colours of a SmartArt panel', () => {
	it('is the light colour of the theme, with words that read on it', () => {
		for (const shape of [
			panel(boxList(), { accent1: '#4472C4', lt1: LIGHT }),
			panel({ ...boxList(), themeLightColor: LIGHT }),
		]) {
			expect(shape.fillColor).toBe(LIGHT);
			expect(shape.fontColor?.toLowerCase()).toBe('#ffffff');
		}
		expect(panel(boxList()).fillColor).toBe('#FFFFFF');
	});

	it("is the one of the diagram's own colour definition when it has the label", () => {
		const shape = panel({
			...boxList(),
			themeLightColor: LIGHT,
			colorTransform: {
				fillColors: ['#4472C4'],
				lineColors: [],
				roleColors: {
					conFgAcc1: { fill: ['#FFF8E1'], line: ['#AA0000'], textFill: ['#112233'] },
				},
			},
		});
		expect(shape).toMatchObject({
			fillColor: '#FFF8E1',
			strokeColor: '#AA0000',
			fontColor: '#112233',
		});
	});

	it("saves a diagram made in a dark deck with the deck's own light colour", async () => {
		const { handler, createSlide } = await PptxHandler.create({
			title: 'Dark',
			theme: { colors: { lt1: LIGHT, dk1: '#F0F0F0' } },
		});
		const slide = createSlide('Blank').build();
		slide.elements.push({
			type: 'smartArt',
			id: 'sa',
			name: 'SmartArt',
			x: 0,
			y: 0,
			...FRAME,
			smartArtData: boxList(),
		} as SmartArtPptxElement);
		const bytes = await handler.save([slide]);
		const loaded = await new PptxHandler().load(bytes.slice().buffer as ArrayBuffer);
		const saved = loaded.slides[0]!.elements.find(
			(element): element is SmartArtPptxElement => element.type === 'smartArt',
		)!.smartArtData!;
		expect(saved.themeLightColor?.replace('#', '').toUpperCase()).toBe(LIGHT.slice(1));
		const box = saved.drawingShapes!.find(({ text }) => text?.includes('Detail'))!;
		expect(box.fillColor?.toUpperCase()).toBe(LIGHT);
	});

	it('uses effective bg1 when the slide master clrMap swaps light and dark colours', async () => {
		const JSZip = (await import('jszip')).default;
		const { handler, createSlide } = await PptxHandler.create({
			title: 'Swapped',
			theme: { colors: { dk1: '#141414', lt1: '#FAFAFA' } },
		});
		const slide = createSlide('Blank').build();
		slide.elements.push({
			type: 'smartArt',
			id: 'sa',
			name: 'SmartArt',
			x: 0,
			y: 0,
			...FRAME,
			smartArtData: boxList(),
		} as SmartArtPptxElement);
		const bytes = await handler.save([slide]);
		const zip = await JSZip.loadAsync(bytes);
		const masterPath = 'ppt/slideMasters/slideMaster1.xml';
		const masterXml = await zip.file(masterPath)!.async('string');
		zip.file(masterPath, masterXml.replace(/bg1="lt1"\s+tx1="dk1"/u, 'bg1="dk1" tx1="lt1"'));
		const swappedBytes = await zip.generateAsync({ type: 'uint8array' });
		const loaded = await new PptxHandler().load(swappedBytes.buffer as ArrayBuffer);
		const saved = loaded.slides[0]!.elements.find(
			(element): element is SmartArtPptxElement => element.type === 'smartArt',
		)!.smartArtData!;
		expect(saved.themeLightColor?.replace('#', '').toUpperCase()).toBe('141414');
	});
});

describe('the words of an unfilled SmartArt text box', () => {
	const upward = (roleColors?: Record<string, { fill: []; line: []; textFill: string[] }>) => {
		const { id } = listBuiltinSmartArtLayouts().find(({ title }) => title === 'Upward Arrow')!;
		const data = textSmartArtData([{ text: 'One', level: 0 }], id, 'x')!;
		const colorTransform = {
			fillColors: ['#4472C4'],
			lineColors: [],
			...(roleColors && { roleColors }),
		};
		return relayoutSmartArt({ ...data, colorTransform }, FRAME.width, FRAME.height).find(
			({ text }) => text?.trim() === 'One',
		)!;
	};

	it("take the definition's text colour, white included", () => {
		const box = upward({ revTx: { fill: [], line: [], textFill: ['#FFFFFF'] } });
		expect(box.fillNone).toBe(true);
		expect(box.fontColor).toBe('#FFFFFF');
	});

	it('are dark on the page without one', () => {
		expect(upward().fontColor?.toLowerCase()).not.toBe('#ffffff');
	});
});
