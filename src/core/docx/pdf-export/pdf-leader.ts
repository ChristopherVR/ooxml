/**
 * Where Word draws a tab leader's characters, loaded with the PDF export (issues #396, #432, #440
 * and #441). The placement rule is shared with Print Layout (`layout/tab-leader`). DOM-free.
 */
import { leaderOriginPx } from '../layout/leader-origin';
import { tabLeaderRun } from '../layout/tab-leader';
import type { LayoutFontSpec, LayoutFragment } from '../layout/index';
import type { DocxPdfText } from './pdf-text';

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
