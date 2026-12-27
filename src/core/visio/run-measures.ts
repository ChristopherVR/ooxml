import { isEastAsianChar } from '../text/east-asian';
import { loadModule } from './load-module';
import type { VisioShape, VisioText, VisioTextRun } from './model';

/** Whether a text has Chinese, Japanese or Korean characters (`some`), or nothing else (`every`). */
export const eastAsian = (text: string, how: 'some' | 'every'): boolean =>
	(how === 'every' || /[\u1100-\uffff]/.test(text)) && [...text][how](isEastAsianChar);

const sameFace = (a: VisioTextRun, b: VisioTextRun): boolean =>
	a.fontFamily === b.fontFamily && a.bold === b.bold && a.italic === b.italic;

/**
 * Whether how a text is drawn depends on more of its fonts than their advances: it mixes fonts, a
 * paragraph mark in another font than the text included, or it has raised or lowered characters.
 */
const needsMeasures = ({ runs }: VisioText): boolean =>
	runs.some((run) => run.position || !sameFace(run, runs[0]!) || eastAsian(run.text, 'some'));

/**
 * Gives the runs of such texts what Visio lays their lines out with (`VisioTextRun.ascent` and the
 * fields after it). The table loads with the first drawing that needs it; where it cannot, the lines
 * are as high as those in one font.
 */
export async function measureRunFonts(
	lists: readonly (readonly VisioShape[])[],
	check: () => void,
): Promise<void> {
	const texts: VisioText[] = [];
	const pending = [...lists];
	for (let shapes = pending.pop(); shapes; shapes = pending.pop())
		for (const shape of shapes) {
			check();
			if (needsMeasures(shape.text)) texts.push(shape.text);
			if (shape.children.length) pending.push(shape.children);
		}
	if (!texts.length) return;
	const load = await loadModule(() => import('./font-measures')).catch(() => undefined);
	for (const { runs } of load ? texts : []) {
		check();
		load!.setFontMeasures(runs, (text) => eastAsian(text, 'some'));
	}
}
