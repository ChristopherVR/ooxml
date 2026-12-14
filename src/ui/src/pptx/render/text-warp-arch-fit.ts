import type { PptxTextWarpPreset, TextSegment, TextStyle } from 'ooxml-core/pptx';

import { layoutWarpLines, type WarpParagraphLayout } from 'ooxml-core/drawingml';
export {
	archFitSweep,
	circleFitSweep,
	warpFitCapacity,
	warpFitScale,
	type WarpParagraphLayout,
} from 'ooxml-core/drawingml';
import { DEFAULT_TEXT_FONT_SIZE } from '../constants';
import { measureTextAdvance } from './text-warp-envelope-measure';
import { resolveWarpRunPaint } from './text-warp-run-paint';

/** The advance width (px) of a paragraph's runs as rendered, or `undefined` with nothing to measure with. */
export function measureWarpParagraphWidth(
	segments: readonly TextSegment[],
	elementStyle: TextStyle | undefined,
): number | undefined {
	let total = 0;
	for (const segment of segments) {
		const paint = resolveWarpRunPaint(segment, elementStyle, '#000000', DEFAULT_TEXT_FONT_SIZE);
		const weight = paint.fontWeight;
		const width = measureTextAdvance(segment.text, {
			fontFamily: paint.fontFamily,
			fontSizePx: paint.fontSizePx,
			bold: weight === 'bold' || (weight !== undefined && Number(weight) >= 600),
			italic: paint.fontStyle === 'italic',
		});
		if (width === undefined) {
			return undefined;
		}
		total += width;
	}
	return total;
}

export function warpParagraphLayouts(
	preset: PptxTextWarpPreset,
	width: number,
	height: number,
	paragraphs: readonly { segments: readonly TextSegment[] }[],
	adj: number | undefined,
	adj2: number | undefined,
	elementStyle: TextStyle | undefined,
): WarpParagraphLayout[] {
	let largest = 0;
	for (const paragraph of paragraphs) {
		for (const segment of paragraph.segments) {
			largest = Math.max(
				largest,
				resolveWarpRunPaint(segment, elementStyle, '#000000', DEFAULT_TEXT_FONT_SIZE).fontSizePx,
			);
		}
	}
	return layoutWarpLines(preset, width, height, paragraphs.length, adj, adj2, largest, (index) =>
		measureWarpParagraphWidth(paragraphs[index]!.segments, elementStyle),
	);
}
