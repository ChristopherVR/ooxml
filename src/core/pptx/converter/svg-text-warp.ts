import { layoutWarpLines } from '../../drawingml';
import type { TextSegment, TextStyle } from '../core/types/text';
import { isParagraphSeparatorSegment } from '../core/utils/text-segment-paragraph-break';
import { measureSvgTextRun, type SvgTextMeasurer } from './svg-text-lines';
import { svgAttributes } from './svg-xml';

type ArcStyle = TextStyle & {
	textWarpPreset: 'textArchUp' | 'textArchDown' | 'textCircle' | 'textButton';
};

/** These presets rotate glyphs along a baseline. Envelope presets need glyph outlines instead. */
export function supportsSvgWarp(
	style: TextStyle | undefined,
	width: number,
	height: number,
): style is ArcStyle {
	if (!(width > 0 && height > 0 && Number.isFinite(width) && Number.isFinite(height))) return false;
	const preset = style?.textWarpPreset;
	return (
		preset === 'textArchUp' ||
		preset === 'textArchDown' ||
		preset === 'textCircle' ||
		preset === 'textButton'
	);
}

interface WarpOptions {
	width: number;
	height: number;
	style: ArcStyle;
	fontFamily: string;
	fontSize: number;
	measure: SvgTextMeasurer | undefined;
	segments: TextSegment[];
	openText: string;
	span: (segment: TextSegment) => string;
	registerPath: (d: string) => string;
}

export function renderSvgWarp(options: WarpOptions): string {
	const {
		width,
		height,
		style,
		fontFamily,
		fontSize,
		measure,
		segments,
		openText,
		span,
		registerPath,
	} = options;
	// Keep authored breaks. Long lines shrink to the available sweep instead of wrapping.
	const lines: TextSegment[][] = [];
	let current: TextSegment[] = [];
	let largest = 0;
	for (const run of segments) {
		if (isParagraphSeparatorSegment(run) || run.isLineBreak) {
			current = [];
			continue;
		}
		for (const [index, text] of run.text.split(/\r\n|[\r\n]/u).entries()) {
			if (index) current = [];
			if (!text) continue;
			if (!current.length) lines.push(current);
			largest = Math.max(largest, run.style.fontSize ?? fontSize);
			current.push({
				...run,
				text,
				style: {
					...run.style,
					bold: run.style.bold ?? style.bold,
					italic: run.style.italic ?? style.italic,
				},
			});
		}
	}
	const layouts = layoutWarpLines(
		style.textWarpPreset,
		width,
		height,
		lines.length,
		style.textWarpAdj,
		style.textWarpAdj2,
		largest,
		(index) =>
			lines[index]!.reduce(
				(sum, run) => sum + measureSvgTextRun(run.text, run, fontSize, fontFamily, measure),
				0,
			),
	);
	return lines
		.map((line, index) => {
			const { d, fitScale } = layouts[index]!;
			const ref = '#' + registerPath(d);
			const runs = line
				.map((run) =>
					span({
						...run,
						style: {
							...run.style,
							fontSize: (run.style.fontSize ?? fontSize) * fitScale,
							characterSpacing: (run.style.characterSpacing ?? 0) * fitScale,
						},
					}),
				)
				.join('');
			const path = svgAttributes({
				href: ref,
				'xlink:href': ref,
				startOffset: '50%',
				'xml:space': 'preserve',
			});
			return openText + '<textPath' + path + '>' + runs + '</textPath></text>';
		})
		.join('');
}
