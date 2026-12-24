import { writeFile } from 'node:fs/promises';

import { PptxHandler } from 'pptx-viewer-core';

/** Fills no contrast theme uses: a slide drawn in system colours shows neither. */
export const BACKGROUND_RGB = [18, 94, 90] as const;
export const SHAPE_RGB = [214, 84, 132] as const;

const hex = (rgb: readonly number[]): string =>
	`#${rgb.map((channel) => channel.toString(16).padStart(2, '0')).join('')}`;

/** The text box the editing test types in. */
export const EDITED_TEXT = 'Type here';

/**
 * A deck whose slides all have the {@link BACKGROUND_RGB} background and a large
 * {@link SHAPE_RGB} shape. The first adds text with its own colour, highlighted text, text without
 * a colour, a gradient shape, a table and a chart.
 */
export async function writeAuthorColorsDeck(path: string): Promise<string> {
	const { handler, data, createSlide } = await PptxHandler.createBlank({ initialSlideCount: 0 });
	const blank = () =>
		createSlide('Blank')
			.setBackground({ type: 'solid', color: hex(BACKGROUND_RGB) })
			.addShape('rect', {
				x: 60,
				y: 380,
				width: 520,
				height: 300,
				fill: { type: 'solid', color: hex(SHAPE_RGB) },
			});
	const first = blank()
		.addText([{ text: EDITED_TEXT, style: { color: '#FFE0B2', fontSize: 40 } }], {
			x: 60,
			y: 40,
			width: 520,
			height: 80,
		})
		.addText([{ text: 'Highlighted', style: { color: '#7A1F5C', fontSize: 40 } }], {
			x: 60,
			y: 140,
			width: 520,
			height: 80,
		})
		.addText('No colour of its own', { x: 60, y: 240, width: 520, height: 80 })
		.addShape('ellipse', {
			x: 660,
			y: 40,
			width: 240,
			height: 160,
			fill: {
				type: 'gradient',
				angle: 0,
				stops: [
					{ color: '#C2410C', position: 0 },
					{ color: '#0E7490', position: 100 },
				],
			},
		})
		.addTable(
			{
				rows: [
					{ cells: [{ text: 'A', fill: { type: 'solid', color: '#B45309' } }, { text: 'B' }] },
					{ cells: [{ text: 'C' }, { text: 'D', style: { color: '#9D174D' } }] },
				],
				firstRow: true,
				bandRows: true,
			},
			{ x: 660, y: 230, width: 520, height: 120 },
		)
		.addChart(
			'bar',
			{ categories: ['Q1', 'Q2'], series: [{ name: 'Sales', values: [4, 7] }], hasLegend: true },
			{ x: 660, y: 380, width: 520, height: 300 },
		)
		.build();
	for (const element of first.elements) {
		const segments = 'textSegments' in element ? element.textSegments : undefined;
		for (const segment of segments ?? []) {
			if (segment.text === 'Highlighted') segment.style.highlightColor = '#FFD27F';
		}
	}
	data.slides.push(first, blank().build(), blank().build());
	await writeFile(path, await handler.save(data.slides));
	return path;
}
