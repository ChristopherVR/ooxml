/**
 * Small caps as Office draws them: the run is cut into pieces, and the pieces a product reduces
 * are drawn as capitals at a smaller size, in the font's own capitals (never its small-cap glyphs
 * or a browser's synthesis). Which characters are reduced and the size differ by product, so each
 * passes its own rule; the splitting is shared. DOM-free.
 *
 * Kept out of the `ooxml-core/text` entry (its byte budget): docx and pptx import this file, and
 * reach consumers through `ooxml-core/docx/ui` and `ooxml-core/pptx`.
 */

/** One piece of a small-caps run: `from`/`to` are offsets in the source text. */
export interface SmallCapsPiece {
	/** What is drawn: the piece in capitals (its source text where it has no single capital). */
	text: string;
	/** Drawn at the reduced size. */
	small: boolean;
	from: number;
	to: number;
}

/** A piece with the size (px) it is drawn at. */
export interface SmallCapsRun extends SmallCapsPiece {
	sizePx: number;
}

/**
 * PowerPoint reduces lowercase letters only: spaces, digits, punctuation and capitals keep the
 * run's size (PowerPoint 16 COM `BoundWidth` and its PDFs: a space in 20 pt Arial small caps is
 * 5.5 pt between lowercase letters as between capitals; `1`, `.` and `,` stay 20 pt).
 */
export const POWERPOINT_SMALL_CAPS = /(?<small>(?:\p{Ll}\p{M}*)+)|\P{Ll}+/gu;

/** Word draws small caps at 0.8 of the run's size, rounded to a half point (measured, Word 16). */
export const SMALL_CAPS_SCALE = 0.8;

/**
 * The size (pt) Word draws the lowercase letters of a small-caps run of `pt` at: 0.8 of it, on a
 * whole half point (Word 16's PDFs for 8 to 72 pt in half-point steps: 11 pt gives 9 pt, not 8.8;
 * 9 pt gives 7 pt, 12 pt gives 9.5 pt; checked in Arial, Times New Roman and Calibri).
 */
export function smallCapsSizePt(pt: number): number {
	// Half points of 0.8 of the size (1.6 is 2 * 0.8 exactly, so this is bit for bit the same).
	return Math.round(pt * 1.6) / 2;
}

/**
 * Splits `text` with `pattern` (whose `small` group matches the reduced pieces) into pieces drawn
 * at `sizePx`, the reduced ones at `reduce(sizePx)`. Each piece is drawn in capitals. The
 * rule defaults to Word's: lowercase letters and every space, even a space between capitals (Word
 * 16: a space is 2.23 pt in 11 pt Times New Roman bold small caps, 2.75 pt without), at
 * {@link smallCapsSizePt}. The pattern is written out here, not named, for the byte budget of
 * the Word PDF export.
 */
export function smallCapsRuns(
	text: string,
	sizePx: number,
	pattern = /(?<small>(?:[\p{Ll} ]\p{M}*)+)|[^\p{Ll} ]+/gu,
	reduce = (px: number) => smallCapsSizePt(px * 0.75) / 0.75,
): SmallCapsRun[] {
	return [...text.matchAll(pattern)].map((m) => {
		const small = m.groups!.small !== undefined;
		return {
			text: m[0].toUpperCase(),
			sizePx: small ? reduce(sizePx) : sizePx,
			small,
			from: m.index,
			to: m.index + m[0].length,
		};
	});
}

/** PowerPoint draws the lowercase letters of a small-caps run at a plain 0.8 of its size. */
export const POWERPOINT_SMALL_CAPS_SCALE = 0.8;

/** Whether `char` has a capital of its own (ß and the ligatures have none: PowerPoint keeps them). */
const hasSingleCapital = (char: string) => [...char.toUpperCase()].length === 1;

/**
 * Small caps as PowerPoint 16 draws them (measured with COM and its PDF export): each lowercase
 * letter as its capital at a plain 0.8 of the run's size, with no rounding (11 pt gives 8.8 pt,
 * 13 pt 10.4 pt, in Arial, Times New Roman and Calibri), everything else at full size. A lowercase
 * letter with no single capital (ß) keeps its own glyph at the reduced size, in a piece of its own
 * whose `text` is its source, so a renderer that capitalises with CSS can leave that piece alone.
 */
export function powerPointSmallCapsRuns(text: string, sizePx: number): SmallCapsRun[] {
	const scale = (px: number) => px * POWERPOINT_SMALL_CAPS_SCALE;
	return smallCapsRuns(text, sizePx, POWERPOINT_SMALL_CAPS, scale).flatMap((run) => {
		const source = text.slice(run.from, run.to);
		if (!run.small || [...source.replace(/\p{M}/gu, '')].every(hasSingleCapital)) return [run];
		const out: SmallCapsRun[] = [];
		for (const m of source.matchAll(/\p{Ll}\p{M}*/gu)) {
			const from = run.from + m.index;
			const keep = !hasSingleCapital(String.fromCodePoint(m[0].codePointAt(0)!));
			const last = out[out.length - 1];
			const lastKept = last !== undefined && last.text === text.slice(last.from, last.to);
			if (last && !keep && !lastKept) {
				last.text += m[0].toUpperCase();
				last.to = from + m[0].length;
			} else {
				out.push({
					text: keep ? m[0] : m[0].toUpperCase(),
					sizePx: run.sizePx,
					small: true,
					from,
					to: from + m[0].length,
				});
			}
		}
		return out;
	});
}

/**
 * The scale of PowerPoint's small-caps pieces for a run with `a:rPr/@baseline`: 0.8, or none in a
 * superscript or subscript run, whose lowercase letters PowerPoint draws as capitals at the
 * script's own size (COM: 20 pt `baseline="30000"` small caps "Ab cd" draws every letter at
 * 13.33 pt, as the same run without small caps draws its capital).
 */
export const powerPointSmallCapsScale = (baseline: number | undefined): number =>
	baseline ? 1 : POWERPOINT_SMALL_CAPS_SCALE;

/**
 * Small caps as Visio 16 draws them (`Char.Style` bit 8; `TEXTWIDTH` of 12, 20 and 36 pt Arial,
 * Times New Roman and Calibri over six strings, and its PDF export): PowerPoint's rule at the same
 * plain 0.8, with no rounding. Each lowercase letter is its capital at 0.8 of the run's size;
 * spaces, digits, punctuation and capitals keep the full size (`Char.Case` is ignored under it).
 */
export const visioSmallCapsRuns = (text: string, sizePx: number): SmallCapsRun[] =>
	smallCapsRuns(text, sizePx, POWERPOINT_SMALL_CAPS, (px) => px * 0.8);
