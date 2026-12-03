/**
 * Where Word draws a tab leader's characters, loaded with the PDF export (issues #396, #432, #440
 * and #441). The placement rule is shared with Print Layout (`layout/tab-leader`). DOM-free.
 */
import { leaderOriginPx } from '../layout/leader-origin';
import { tabLeaderRun } from '../layout/tab-leader';
import type { LayoutFontSpec, LayoutFragment } from '../layout/index';
import type { DocxPdfText } from './pdf-text';
import { wordPdfTextRunColumnPx } from './pdf-word-baseline';

const ROWS_PER_PX = 600 / 96;
const LEADER_CHUNK = 32;

/**
 * Word snaps each batch of 32 leader dots back to the scaled PDF column grid.
 * Keep one selectable text run by writing the shift between batches as a PDF text adjustment.
 */
export function dotLeaderPdfPlacement(
	x: number,
	dots: number,
	width: number,
	drawSize: number,
	pageWidth: number,
	glyphWidthEm: number,
) {
	const pitch = width / dots;
	const column = (offset: number) =>
		wordPdfTextRunColumnPx(Math.round((x + offset * pitch) * ROWS_PER_PX), pageWidth);
	const adjustments: number[] = [];
	const start = column(0);
	let previous = start;
	for (let i = LEADER_CHUNK; i < dots; i += LEADER_CHUNK) {
		const next = column(i);
		adjustments[i - 1] = ((previous + LEADER_CHUNK * pitch - next) * 1000) / drawSize;
		previous = next;
	}
	return {
		x: start,
		spacing: {
			scale: 100,
			character: pitch - (glyphWidthEm * drawSize) / 1000,
			adjustments,
		},
	};
}

/**
 * The characters of `fragment`'s leader and where they go in the space `text` draws in, from `x`,
 * where the text before the tab ends. `undefined` for a rule leader.
 */
export function leaderRun(
	text: Pick<DocxPdfText, 'measurer' | 'origin' | 'paragraphXPx'>,
	fragment: LayoutFragment,
	font: LayoutFontSpec,
	x: number,
): { text: string; widthPx: number; xPx: number } | undefined {
	const run = tabLeaderRun(
		text.measurer,
		fragment.leader!,
		fragment.widthPx,
		font,
		text.paragraphXPx + (text.origin ? leaderOriginPx(...text.origin) : 0),
		x - text.paragraphXPx,
		fragment.leaderPreviousStopPx,
	);
	return run && { text: run.text, widthPx: run.widthPx, xPx: text.paragraphXPx + run.xPx };
}
