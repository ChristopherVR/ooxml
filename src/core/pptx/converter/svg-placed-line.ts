// Its own module: only the deck export needs it, which is loaded on demand.
import { at } from '../../geometry/indexed';
import type { TextSegment } from '../core/types/text';
import { POWERPOINT_SINGLE_LINE_PITCH } from '../core/utils/powerpoint-baseline';
import type { SvgTextSegment } from './svg-text-runs';
import { svgAttributes as attrs } from './svg-xml';

export interface SvgPlacedLine {
	runs: readonly TextSegment[];
	x: number;
	anchor: string;
	baseline: number;
	rtl: boolean;
	/** Size and colour of a run that names none. */
	fontSize: number;
	color: string;
}

type DrawRuns = (
	runs: readonly TextSegment[],
	x: number,
	anchor: string,
	baseline: number,
	rtl: boolean,
) => string;

const isRightToLeft = (text: string) =>
	/[\p{Script=Arabic}\p{Script=Hebrew}\p{Script=Syriac}\p{Script=Thaana}\p{Script=Nko}]/u.test(
		text,
	);

/**
 * A line with highlights or equations. They are not text, so they are placed by the measured
 * advances of the runs (`widths`).
 */
export function drawPlacedLine(
	{ runs, x, anchor, baseline, rtl, fontSize, color }: SvgPlacedLine,
	widths: readonly number[],
	drawRuns: DrawRuns,
): string {
	const total = widths.reduce((sum, width) => sum + width, 0);
	const from = anchor === 'middle' ? x - total / 2 : anchor === 'end' ? x - total : x;
	let before = 0;
	const lefts = widths.map((width) => {
		const left = rtl ? from + total - before - width : from + before;
		before += width;
		return left;
	});
	const highlights = runs.map((run, index) => {
		const size = run.style.fontSize ?? fontSize;
		return run.style.highlightColor && run.text
			? `<rect${attrs({
					x: lefts[index],
					y: baseline - size * 0.95,
					width: widths[index],
					height: size * POWERPOINT_SINGLE_LINE_PITCH,
					fill: run.style.highlightColor,
				})} />`
			: '';
	});
	if (!runs.some((run) => (run as SvgTextSegment).drawing))
		return highlights.join('') + drawRuns(runs, x, anchor, baseline, rtl);
	const pieces = runs.map((run, index) => {
		const { drawing } = run as SvgTextSegment;
		const left = at(lefts, index);
		if (!drawing)
			return run.text
				? drawRuns([run], left, 'start', baseline, rtl && isRightToLeft(run.text))
				: '';
		const top = baseline + drawing.descentPx - drawing.heightPx;
		return `<g${attrs({ transform: `translate(${left} ${top})`, color: drawing.color ?? run.style.color ?? color })}>${drawing.svg}</g>`;
	});
	return highlights.join('') + pieces.join('');
}
