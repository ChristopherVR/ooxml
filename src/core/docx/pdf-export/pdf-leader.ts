/**
 * Where Word draws a tab leader's characters, loaded with the PDF export (issues #396, #432, #440
 * and #441). The placement rule is shared with Print Layout (`layout/tab-leader`). DOM-free.
 */
import { leaderOriginPx } from '../layout/leader-origin';
import { tabLeaderRun } from '../layout/tab-leader';
import type { LayoutFontSpec, LayoutFragment } from '../layout/index';
import type { DocxPdfText } from './pdf-text';
import { wordPdfPx } from './pdf-units';

/**
 * The characters of `fragment`'s leader and where they go in the space `text` draws in, from `x`,
 * where the text before the tab ends. `undefined` for a rule leader.
 */
export function leaderRun(
	text: Pick<DocxPdfText, 'measurer' | 'origin' | 'paragraphXPx'>,
	fragment: LayoutFragment,
	font: LayoutFontSpec,
	x: number,
):
	| {
			text: string;
			widthPx: number;
			xPx: number;
			leadingSpaceXPx?: number;
			trailingSpaceXPx?: number;
	  }
	| undefined {
	const run = tabLeaderRun(
		text.measurer,
		fragment.leader!,
		fragment.widthPx,
		font,
		text.paragraphXPx + (text.origin ? leaderOriginPx(...text.origin) : 0),
		x - text.paragraphXPx,
	);
	if (!run) return undefined;
	const start = text.paragraphXPx + run.xPx;
	const end = start + run.widthPx;
	// Word writes a space where an incomplete cell leaves a gap beside the leader glyphs.
	return {
		text: run.text,
		widthPx: run.widthPx,
		xPx: start,
		...(wordPdfPx(start) > wordPdfPx(x) ? { leadingSpaceXPx: x } : {}),
		...(wordPdfPx(x + fragment.widthPx) > wordPdfPx(end) ? { trailingSpaceXPx: end } : {}),
	};
}
