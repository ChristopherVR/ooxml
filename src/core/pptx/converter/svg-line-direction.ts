// Its own module: loaded by the exports that meet right-to-left text.
import { bidiLevels } from '../../text/bidi-levels';
import { visualPieces } from '../../text/bidi-runs';
import { needsBidi } from '../../text/bidi-scan';
import type { TextSegment } from '../core/types/text';

const LEFT_TO_RIGHT = '\u200e';
const RIGHT_TO_LEFT = '\u200f';
const ARABIC = '\u061c';

const ARABIC_LETTER = /[\p{Script=Arabic}\p{Script=Syriac}\p{Script=Thaana}\u061c]/u;
const LETTER = /[\p{L}\u200e\u200f\u061c]/u;
const LETTER_OR_DIGIT = /[\p{L}\p{Nd}\u200e\u200f\u061c]/u;

const markOf = (letter: string) =>
	ARABIC_LETTER.test(letter) ? ARABIC : needsBidi(letter) ? RIGHT_TO_LEFT : LEFT_TO_RIGHT;

const textOf = (line: readonly TextSegment[]) => line.map(({ text }) => text).join('');

/** An invisible run: without a size, it takes no room and has no say in the height of its line. */
const markRun = (text: string): TextSegment => ({ text, style: { fontSize: 0 } });

/**
 * Each line of a paragraph is a text of its own in the drawing, so whoever orders it sees only that
 * line. The direction of a sign or a number at its start or end can depend on the letters of the
 * lines beside it ("hello," before a line break stays "hello," in a right-to-left paragraph). Where
 * it does, an invisible direction mark stands in for the nearest letter there.
 */
export function markLineDirections(lines: TextSegment[][], rtl: boolean): void {
	const texts = lines.map(textOf);
	if (lines.length < 2 || (!rtl && !texts.some(needsBidi))) return;
	const base = rtl ? 'rtl' : 'ltr';
	// A space stands for the break, as in the text the lines were broken from.
	const levels = bidiLevels(texts.join(' '), base);
	/** The letter before each line, and the first letter or number after it. */
	const before: (string | undefined)[] = [];
	let last: string | undefined;
	for (const text of texts) {
		before.push(last);
		last =
			Array.from(text)
				.reverse()
				.find((char) => LETTER.test(char)) ?? last;
	}
	const after: (string | undefined)[] = [];
	let next: string | undefined;
	for (let index = texts.length - 1; index >= 0; index--) {
		after[index] = next;
		next = LETTER_OR_DIGIT.exec(texts[index]!)?.[0] ?? next;
	}
	let at = 0;
	for (const [index, line] of lines.entries()) {
		const text = texts[index]!;
		const own = bidiLevels(text, base);
		const differs = own.some((level, unit) => level !== levels[at + unit]);
		at += text.length + 1;
		if (!differs) continue;
		const previous = before[index];
		if (previous) line.unshift(markRun(markOf(previous)));
		let following = after[index];
		if (!following) continue;
		// A number goes with the letters before it: left to right after Latin ones, else like Hebrew.
		if (!LETTER.test(following)) {
			const letter = before[index + 1];
			following = letter && markOf(letter) === LEFT_TO_RIGHT ? LEFT_TO_RIGHT : RIGHT_TO_LEFT;
		}
		line.push(markRun(markOf(following)));
	}
}

/** The runs of a line from left to right, cut where the direction changes. */
export function displayOrder(
	runs: readonly TextSegment[],
	rtl: boolean,
): { run: TextSegment; rtl: boolean }[] {
	let line = '';
	const pieces = runs.map((run) => {
		const at = line.length;
		line += run.text;
		return { run, text: run.text, at };
	});
	if (!rtl && !needsBidi(line)) return runs.map((run) => ({ run, rtl: false }));
	return visualPieces(pieces, bidiLevels(line, rtl ? 'rtl' : 'ltr')).map((piece) => ({
		run: piece.text === piece.run.text ? piece.run : { ...piece.run, text: piece.text },
		rtl: piece.rtl,
	}));
}
