import { isEastAsianChar } from '../text/east-asian';
import { PAGE_NAME } from './background-fields';
import { loadModule } from './load-module';
import type { VisioMeasuredRun } from './font-measures';
import type {
	VisioLetterLines,
	VisioParagraph,
	VisioShape,
	VisioText,
	VisioTextRun,
} from './model';

/** Whether a text has Chinese, Japanese or Korean characters. */
export const eastAsian = (text: string): boolean =>
	/[\u1100-\uffff]/.test(text) && [...text].some(isEastAsianChar);

/** What of a bullet is looked at for its fonts, however long a file makes it. */
export const measuredBullet = (text: string): string => text.slice(0, 64);

export const HANGUL = /[\u1100-\u11ff\u3130-\u318f\ua960-\ua97f\uac00-\ud7ff]/;
const HAN = /[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff\u{20000}-\u{3ffff}]/u;
const VARIATION = /\p{Variation_Selector}/u;
/** Which of a run's shares a character counts with; a variation selector goes with its letter. */
const shareOf = (char: string) =>
	HANGUL.test(char)
		? 'hangulAscent'
		: HAN.test(char)
			? 'hanAscent'
			: isEastAsianChar(char)
				? 'kanaAscent'
				: VARIATION.test(char)
					? undefined
					: 'ascent';

/** The `ascent` of each font that `text` of a run is drawn in, or that of the run without text. */
export function fontShares(run: Partial<VisioTextRun>, text = ''): Iterable<number | undefined> {
	if (run.hanAscent === undefined) return [run.ascent];
	const keys = new Set<ReturnType<typeof shareOf>>();
	for (const char of text) keys.add(shareOf(char));
	keys.delete(undefined);
	return keys.size ? Array.from(keys, (key) => run[key!]) : [run.ascent];
}

/**
 * How Visio raises and lowers letters of every Chinese, Japanese and Korean font it was recorded
 * with, whatever the font itself says (`font-measures.ts`).
 */
const ASIAN_SIZE = 0.667;
const ASIAN_RISE = 0.3;
const ASIAN_DROP = 0.14;

/**
 * A run as it is laid out. A raised or lowered one is cut where it changes between Asian letters and
 * others: each has the size and shift of its own font. Any other run stays whole.
 */
export function laidOutPieces(run: VisioTextRun): VisioTextRun[] {
	if (!run.position || run.hanAscent === undefined || !eastAsian(run.text)) return [run];
	const pieces: VisioTextRun[] = [];
	let piece: VisioTextRun | undefined,
		asian = false;
	for (const char of run.text) {
		const share = shareOf(char);
		if (piece && (!share || asian === (share !== 'ascent'))) {
			piece.text += char;
			continue;
		}
		asian = !!share && share !== 'ascent';
		piece = { ...run, text: char };
		if (asian) {
			piece.positionSize = ASIAN_SIZE;
			piece.positionShift = run.position === 'superscript' ? ASIAN_RISE : -ASIAN_DROP;
		}
		pieces.push(piece);
	}
	return pieces;
}

/** Whether a run has a line under, over or through its letters. */
export const hasLetterLine = (run: Partial<VisioTextRun>): boolean =>
	!!(
		run.underline ||
		run.doubleUnderline ||
		run.overline ||
		run.strikethrough ||
		run.doubleStrikethrough
	);

/**
 * The parts of a run whose letters have their lines at different places, with those places. They are
 * those of Arial where the font is not known.
 */
export function letterLinePieces(run: VisioTextRun): { text: string; lines: VisioLetterLines }[] {
	const own = run.letterLines ?? ARIAL_LINES;
	if (!run.hanLines) return [{ text: run.text, lines: own }];
	const pieces: { text: string; lines: VisioLetterLines }[] = [];
	for (const char of run.text) {
		const last = pieces.at(-1);
		const lines = {
			ascent: own,
			hanAscent: run.hanLines,
			kanaAscent: run.kanaLines,
			hangulAscent: run.hangulLines,
			none: last?.lines,
		}[shareOf(char) ?? 'none'];
		if (last && (!lines || lines === last.lines)) last.text += char;
		else pieces.push({ text: char, lines: lines ?? own });
	}
	return pieces;
}
const ARIAL_LINES: VisioLetterLines = [0.106, 0.073, 0.234, 0.05, 0.832, 0.251, 0.276];

const sameFace = (a: VisioTextRun, b: VisioTextRun): boolean =>
	a.fontFamily === b.fontFamily &&
	a.fallbackFont === b.fallbackFont &&
	a.bold === b.bold &&
	a.italic === b.italic;

/**
 * Whether how a text is drawn depends on more of its fonts than their advances: it mixes fonts, a
 * paragraph mark in another font than the text included, it has a bullet, raised or lowered characters
 * or lines at its letters, or it is vertical.
 */
const needsMeasures = ({ runs, vertical, paragraphs }: VisioText): boolean =>
	paragraphs?.some(({ bullet }) => bullet) ||
	runs.some(
		(run) =>
			vertical ||
			run.position ||
			hasLetterLine(run) ||
			!sameFace(run, runs[0]!) ||
			eastAsian(run.text),
	);

/**
 * The bullets of a text, each with a run that is measured like it. A built-in one has a font of its
 * own; a character of the user's own is drawn like the first character of its paragraph.
 */
function* bulletRuns({
	runs,
	paragraphs = [],
}: VisioText): Iterable<[NonNullable<VisioParagraph['bullet']>, VisioMeasuredRun]> {
	let index = 0,
		end = runs[0]?.text.length ?? 0;
	for (const { start, bullet } of paragraphs) {
		while (index < runs.length - 1 && end <= start) end += runs[++index]!.text.length;
		if (!bullet) continue;
		const own = bullet.glyph ? undefined : runs[index];
		const asian = own?.asianFontFamily;
		yield [
			bullet,
			{
				...(bullet.glyph ?? { text: measuredBullet(bullet.text), fontFamily: bullet.fontFamily }),
				bold: !!own?.bold,
				italic: !!own?.italic,
				...(asian ? { asianFontFamily: asian } : {}),
			},
		];
	}
}

/**
 * Gives the runs of such texts what Visio lays their lines out with (`VisioTextRun.ascent` and the
 * fields after it). The table loads with the first drawing that needs it; where it cannot, the lines
 * are as high as those in one font and the result is false.
 */
export async function measureRunFonts(
	sheets: readonly { shapes: readonly VisioShape[]; isBackground?: boolean }[],
	check: () => void,
): Promise<boolean> {
	const texts: { text: VisioText; renamed: boolean }[] = [];
	for (const { shapes: top, isBackground } of sheets) {
		const pending = [top];
		for (let shapes = pending.pop(); shapes; shapes = pending.pop())
			for (const { text, children } of shapes) {
				check();
				// The name of the page in front takes the place of this one (`background-fields.ts`).
				const renamed =
					!!isBackground && !!text.fields?.some(({ formula }) => PAGE_NAME.test(formula ?? ''));
				if (renamed || needsMeasures(text)) texts.push({ text, renamed });
				if (children.length) pending.push(children);
			}
	}
	if (!texts.length) return true;
	const load = await loadModule(() => import('./font-measures')).catch(() => undefined);
	if (!load) return false;
	for (const { text, renamed } of texts) {
		check();
		load.setFontMeasures(
			text.runs,
			(part) => renamed || eastAsian(part),
			text.vertical ? () => true : hasLetterLine,
		);
		for (const [bullet, run] of bulletRuns(text)) {
			load.setFontMeasures([run], eastAsian);
			const [ascent] = fontShares(run, run.text);
			if (ascent !== undefined) bullet.ascent = ascent;
		}
	}
	return true;
}
