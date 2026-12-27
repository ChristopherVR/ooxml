// Its own module: only the deck export needs it, which is loaded on demand.
import type { TextSegment } from '../core/types/text';
import { POWERPOINT_SINGLE_LINE_PITCH } from '../core/utils/powerpoint-baseline';
import type { displayOrder } from './svg-line-direction';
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

/**
 * A line with highlights or equations. They are not text, so they are placed by the measured
 * advances of the runs. Right-to-left text also needs `order` (`svg-line-direction.ts`).
 */
export function drawPlacedLine(
	{ runs, x, anchor, baseline, rtl, fontSize, color }: SvgPlacedLine,
	measure: (run: TextSegment) => number,
	drawRuns: DrawRuns,
	order?: typeof displayOrder,
): string {
	let total = 0;
	const pieces = (order?.(runs, rtl) ?? runs.map((run) => ({ run, rtl }))).map((piece) => {
		const before = total;
		const width = measure(piece.run);
		total += width;
		return { ...piece, before, width };
	});
	const from = anchor === 'middle' ? x - total / 2 : anchor === 'end' ? x - total : x;
	const highlights = pieces.map(({ run, before, width }) => {
		const size = run.style.fontSize ?? fontSize;
		return run.style.highlightColor && run.text
			? `<rect${attrs({
					x: from + before,
					y: baseline - size * 0.95,
					width,
					height: size * POWERPOINT_SINGLE_LINE_PITCH,
					fill: run.style.highlightColor,
				})} />`
			: '';
	});
	if (!runs.some((run) => (run as SvgTextSegment).drawing))
		return highlights.join('') + drawRuns(runs, x, anchor, baseline, rtl);
	const parts = pieces.map(({ run, rtl, before }) => {
		const { drawing } = run as SvgTextSegment;
		const left = from + before;
		if (!drawing) return run.text ? drawRuns([run], left, 'start', baseline, rtl) : '';
		const top = baseline + drawing.descentPx - drawing.heightPx;
		return `<g${attrs({ transform: `translate(${left} ${top})`, color: drawing.color ?? run.style.color ?? color })}>${drawing.svg}</g>`;
	});
	return highlights.join('') + parts.join('');
}
