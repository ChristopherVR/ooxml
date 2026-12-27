import { isEastAsianChar } from '../text/east-asian';
import { PAGE_NAME } from './background-fields';
import { loadModule } from './load-module';
import type { VisioShape, VisioText, VisioTextRun } from './model';

/** Whether a text has Chinese, Japanese or Korean characters. */
export const eastAsian = (text: string): boolean =>
	/[\u1100-\uffff]/.test(text) && [...text].some(isEastAsianChar);

const HANGUL = /[\u1100-\u11ff\u3130-\u318f\ua960-\ua97f\uac00-\ud7ff]/;
const HAN = /[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff\u{20000}-\u{3ffff}]/u;
const VARIATION = /\p{Variation_Selector}/u;
/** Which of a run's shares a character counts with. */
const shareOf = (char: string) =>
	HANGUL.test(char)
		? 'hangulAscent'
		: HAN.test(char)
			? 'hanAscent'
			: isEastAsianChar(char)
				? 'kanaAscent'
				: 'ascent';

/**
 * How Visio raises and lowers letters of every Chinese, Japanese and Korean font it was recorded
 * with, whatever the font itself says (`font-measures.ts`).
 */
const ASIAN_SIZE = 0.667;
const ASIAN_RISE = 0.3;
const ASIAN_DROP = 0.14;

/**
 * A run cut where Visio changes to another font for the characters: each piece has the `ascent` of
 * its own font and, raised or lowered, its size and shift. A run nothing is known of stays whole.
 */
export function fontPieces(run: VisioTextRun): VisioTextRun[] {
	if (run.hanAscent === undefined || !eastAsian(run.text)) return [run];
	const pieces: VisioTextRun[] = [];
	let piece: VisioTextRun | undefined, share: ReturnType<typeof shareOf> | undefined;
	for (const char of run.text) {
		const next = share && VARIATION.test(char) ? share : shareOf(char);
		if (piece && next === share) {
			piece.text += char;
			continue;
		}
		share = next;
		piece = { ...run, text: char };
		const ascent = run[next];
		if (ascent !== undefined) piece.ascent = ascent;
		if (run.position && next !== 'ascent') {
			piece.positionSize = ASIAN_SIZE;
			piece.positionShift = run.position === 'superscript' ? ASIAN_RISE : -ASIAN_DROP;
		}
		pieces.push(piece);
	}
	return pieces;
}

const sameFace = (a: VisioTextRun, b: VisioTextRun): boolean =>
	a.fontFamily === b.fontFamily && a.bold === b.bold && a.italic === b.italic;

/**
 * Whether how a text is drawn depends on more of its fonts than their advances: it mixes fonts, a
 * paragraph mark in another font than the text included, or it has raised or lowered characters.
 */
const needsMeasures = ({ runs }: VisioText): boolean =>
	runs.some((run) => run.position || !sameFace(run, runs[0]!) || eastAsian(run.text));

/**
 * Gives the runs of such texts what Visio lays their lines out with (`VisioTextRun.ascent` and the
 * fields after it). The table loads with the first drawing that needs it; where it cannot, the lines
 * are as high as those in one font and the result is false.
 */
export async function measureRunFonts(
	sheets: readonly { shapes: readonly VisioShape[]; isBackground?: boolean }[],
	check: () => void,
): Promise<boolean> {
	const texts: { runs: VisioTextRun[]; renamed: boolean }[] = [];
	for (const { shapes: top, isBackground } of sheets) {
		const pending = [top];
		for (let shapes = pending.pop(); shapes; shapes = pending.pop())
			for (const { text, children } of shapes) {
				check();
				// The name of the page in front takes the place of this one (`background-fields.ts`).
				const renamed =
					!!isBackground && !!text.fields?.some(({ formula }) => PAGE_NAME.test(formula ?? ''));
				if (renamed || needsMeasures(text)) texts.push({ runs: text.runs, renamed });
				if (children.length) pending.push(children);
			}
	}
	if (!texts.length) return true;
	const load = await loadModule(() => import('./font-measures')).catch(() => undefined);
	if (!load) return false;
	for (const { runs, renamed } of texts) {
		check();
		load.setFontMeasures(runs, (text) => renamed || eastAsian(text));
	}
	return true;
}
