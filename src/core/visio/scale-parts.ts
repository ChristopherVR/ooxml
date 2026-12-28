import type { VisioTextRun } from './model';

/** Neighbouring runs of a line with one character scale (`Char.FontScale`) and one direction. */
export interface VisioScalePart {
	scale: number;
	rtl: boolean;
	/** In reading order. */
	runs: VisioTextRun[];
	/** Where the part begins and ends in the text of its line. */
	start: number;
	end: number;
}

/**
 * What runs from the right in such a line: the letters and marks of right-to-left scripts, the
 * right-to-left mark and the Arabic semicolon and question mark. Not the Arabic comma nor any digit.
 */
const RTL_LETTERS =
	/([\u0590-\u060b\u060d-\u065f\u066d-\u06dc\u06de-\u06ef\u06fa-\u08ff\u200f\ufb1d-\ufdff\ufe70-\ufefc\u{10800}-\u{10fff}\u{1e800}-\u{1efff}]+)/u;
const ANY_RTL_LETTER = new RegExp(RTL_LETTERS.source, 'u');

/** Whether a text has a letter or mark that runs from the right. */
export const hasRightToLeft = (text: string): boolean => ANY_RTL_LETTER.test(text);

/**
 * The parts of a line of one character scale and one direction, from left to right. Visio 16 does not
 * order a line by the Unicode algorithm: right-to-left letters run from the right, everything else (spaces,
 * punctuation and all digits) from the left, and the blocks follow the direction of the paragraph.
 */
export function visioScaleParts(
	runs: readonly VisioTextRun[],
	direction: 'ltr' | 'rtl',
): VisioScalePart[] {
	const parts: VisioScalePart[] = [];
	let at = 0;
	for (const run of runs)
		// Splitting by a group puts what it matches at the odd places.
		for (const [index, text] of run.text.split(RTL_LETTERS).entries()) {
			if (!text) continue;
			const scale = run.fontScale ?? 1;
			const rtl = index % 2 === 1;
			const own = text === run.text ? run : { ...run, text };
			const last = parts.at(-1);
			const end = at + text.length;
			if (last?.scale === scale && last.rtl === rtl) {
				last.runs.push(own);
				last.end = end;
			} else parts.push({ scale, rtl, runs: [own], start: at, end });
			at = end;
		}
	const blocks: VisioScalePart[][] = [];
	for (const part of parts) {
		const block = blocks.at(-1);
		if (block?.[0]?.rtl === part.rtl) block.push(part);
		else blocks.push([part]);
	}
	for (const block of blocks) if (block[0]?.rtl) block.reverse();
	return (direction === 'rtl' ? blocks.reverse() : blocks).flat();
}
