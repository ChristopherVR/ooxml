import { textLevels, visualPieces } from '../text/bidi-pieces';
import { needsBidi } from '../text/bidi-scan';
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
 * The parts of a line that mixes character scales, from left to right. Visio 16 orders them from the
 * direction of the paragraph, whatever letter comes first, takes digits for letters that run from the
 * left, and leaves a line without right-to-left letters as it is in every paragraph.
 */
export function visioScaleParts(
	runs: readonly VisioTextRun[],
	direction: 'ltr' | 'rtl',
): VisioScalePart[] {
	const line = runs.map((run) => run.text).join('');
	let length = 0;
	const pieces = runs.map((run) => {
		const at = length;
		length += run.text.length;
		return { text: run.text, at, run, rtl: false };
	});
	const parts: VisioScalePart[] = [];
	for (const { text, at, run, rtl } of needsBidi(line)
		? visualPieces(pieces, textLevels(line.replace(/[0-9]/g, 'a'), direction))
		: pieces) {
		const scale = run.fontScale ?? 1;
		const end = at + text.length;
		const own = text === run.text ? run : { ...run, text };
		const last = parts.at(-1);
		const joins = last?.scale === scale && last.rtl === rtl;
		if (joins && !rtl && last.end === at) {
			last.runs.push(own);
			last.end = end;
		} else if (joins && rtl && last.start === end) {
			last.runs.unshift(own);
			last.start = at;
		} else parts.push({ scale, rtl, runs: [own], start: at, end });
	}
	return parts;
}
