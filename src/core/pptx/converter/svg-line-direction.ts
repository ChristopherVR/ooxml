// Its own module: loaded by the exports that meet right-to-left text.
import { bidiLevels } from '../../text/bidi-levels';
import { visualPieces } from '../../text/bidi-pieces';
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

/** A language of right-to-left letters (`a:rPr/@lang`). */
const RIGHT_TO_LEFT_LANGUAGE = /^(?:ar|ckb|dv|fa|he|iw|ks|prs|ps|sd|syr|ug|ur|yi)(?:-|$)/i;
const inRightToLeft = (run: TextSegment | undefined) =>
	RIGHT_TO_LEFT_LANGUAGE.test(run?.style.language ?? '');

const letters = (text: string) => text.replace(/\s/g, '').length;

/** How many characters of `source`, spaces aside, stand before each of its line breaks. */
function breaksOf(source: readonly TextSegment[]): Set<number> {
	const breaks = new Set<number>();
	let count = 0;
	for (const { text, isLineBreak } of source) {
		if (isLineBreak) breaks.add(count);
		else
			for (const [index, part] of text.split('\n').entries()) {
				if (index) breaks.add(count);
				count += letters(part);
			}
	}
	return breaks;
}

const textOf = (line: readonly TextSegment[]) => line.map(({ text }) => text).join('');

/** An invisible run: without a size, it takes no room and has no say in the height of its line. */
const markRun = (text: string): TextSegment => ({ text, style: { fontSize: 0 } });

/**
 * Each line of a paragraph is a text of its own in the drawing, so whoever orders it sees only that
 * line. The direction of a sign or a number at its start or end can depend on the letters of the
 * lines beside it ("hello," before a line break stays "hello," in a right-to-left paragraph). Where
 * it does, an invisible direction mark stands in for the nearest letter there.
 *
 * PowerPoint 16 does not look across a line break from a sign whose run is in Hebrew, Arabic or
 * another right-to-left language: the comma of such a "hello," stands at the left. `source` holds
 * the runs the lines were broken from, which tell a line break from a line that was full.
 */
export function markLineDirections(
	lines: TextSegment[][],
	rtl: boolean,
	source: readonly TextSegment[] = [],
): void {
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
	const breaks = breaksOf(source);
	let count = 0;
	let broken = false;
	let at = 0;
	for (const [index, line] of lines.entries()) {
		const text = texts[index]!;
		const own = bidiLevels(text, base);
		const differs = own.some((level, unit) => level !== levels[at + unit]);
		at += text.length + 1;
		count += letters(text);
		const alone = broken && inRightToLeft(line[0]);
		broken = breaks.has(count);
		if (!differs) continue;
		const endsAlone = broken && inRightToLeft(line.at(-1));
		const previous = before[index];
		if (previous && !alone) line.unshift(markRun(markOf(previous)));
		let following = after[index];
		if (!following || endsAlone) continue;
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
