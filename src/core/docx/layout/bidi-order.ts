// The visual order of a line's fragments (UAX #9). The levels are resolved once over the whole
// paragraph (`text/bidi-levels.ts`), each line is then put in order, and a word that holds text of
// both directions is split where its direction changes. Every fragment then has one direction, which
// Print Layout, the PDF export, the caret, the selection and the hit test all read.
import { bidiVisualOrder } from '../../text/bidi';
import { bidiLevels } from '../../text/bidi-levels';
import { leadingLevel, resolveBidiRuns } from '../../text/bidi-runs';
import { needsBidi } from '../../text/bidi-scan';
import type { LayoutParagraph, LayoutRun } from './input';
import { sourceLengthOf } from './paragraph-tokens';
import type { LayoutFragment } from './result';

/** Puts the fragments of a line, in reading order, in visual order from the first one's place. */
export type LineOrder = (fragments: LayoutFragment[]) => LayoutFragment[];

/** Stands for a picture or a content control's tag: a neutral character. */
const OBJECT = '\ufffc';
/** How many characters a line can drop before the text of the next fragment. */
const MAX_SKIPPED = 64;
const OVERRIDES = /[\u202d\u202e]/;

const textOf = (run: LayoutRun): string =>
	run.hidden ? '' : run.object || run.contentControlTag ? OBJECT : run.text;

/**
 * The text whose direction Word gives `run` in a left-to-right paragraph. A number between
 * right-to-left words joins them only from a run that is right-to-left itself: from another one,
 * such as the page count of "1 of 5", it reads on from left to right as a Latin word would.
 */
const directedText = (run: LayoutRun): string =>
	run.rtl || run.bidiControls?.length || needsBidi(run.text)
		? textOf(run)
		: textOf(run).replace(/\d/g, 'a');

/**
 * How the lines of `paragraph` are ordered, or undefined when it holds left-to-right text only.
 * `runOffsets` are where its runs start in the paragraph's source and `widthOf` measures text of a
 * run.
 */
export function bidiLineOrder(
	paragraph: LayoutParagraph,
	runOffsets: readonly number[],
	widthOf: (text: string, runIndex: number) => number,
): LineOrder | undefined {
	const { runs } = paragraph;
	const direction = paragraph.direction === 'rtl' ? 'rtl' : 'ltr';
	if (
		direction === 'ltr' &&
		!runs.some((run) => run.rtl || run.bidiControls?.length || needsBidi(run.text))
	)
		return undefined;
	const base = direction === 'rtl' ? 1 : 0;
	const { levels, starts } = resolveBidiRuns(
		runs.map((run) => ({
			text: base ? textOf(run) : directedText(run),
			...(run.bidiControls && { bidiControls: run.bidiControls }),
			...(run.rtl && { rtl: true }),
		})),
		direction,
	);

	/** How far each run's text has been placed, for text without a place of its own in the source. */
	const placed: number[] = [];
	/** Where the text of `fragment` starts in its run's; fragments come in reading order. */
	const offsetIn = (fragment: LayoutFragment, run: LayoutRun): number => {
		const source = fragment.sourceStart;
		if (!run.synthetic && source !== undefined && sourceLengthOf(run) === run.text.length)
			return Math.max(0, source - (runOffsets[fragment.runIndex] ?? 0));
		// A list label or a field's result is one place in the source. Spaces dropped at the end of a
		// line can stand before the fragment.
		const { text, runIndex } = fragment;
		const from = placed[runIndex] ?? 0;
		const skipped = run.text.slice(from, from + text.length + MAX_SKIPPED).indexOf(text);
		const at = from + Math.max(0, skipped);
		placed[runIndex] = at + text.length;
		return at;
	};

	/** The runs whose text holds an override: each is read once, not for every fragment of it. */
	const overriding = new Set(runs.filter((run) => OVERRIDES.test(run.text)));
	const overridden = (text: string, level: number, run: LayoutRun): boolean =>
		run.bidiControls?.at(-1)?.kind === 'bdo' ||
		(overriding.has(run) &&
			bidiLevels(text, level % 2 ? 'rtl' : 'ltr').some((natural) => natural % 2 !== level % 2));

	/** `fragment` in pieces of one level each, in reading order. */
	function pieces(fragment: LayoutFragment): { fragment: LayoutFragment; level: number }[] {
		const run = runs[fragment.runIndex];
		if (!run || fragment.tab) return [{ fragment, level: base }];
		const start = starts[fragment.runIndex]!;
		if (fragment.object || fragment.contentControlTag)
			return [{ fragment, level: levels[start] ?? base }];
		const { text } = fragment;
		const from = offsetIn(fragment, run);
		const at = start + from;
		const exact =
			fragment.sourceStart !== undefined &&
			fragment.sourceEnd === fragment.sourceStart + text.length;
		// Text shown otherwise than it is written (a hyphen added at a line's end) stays whole.
		const split = !fragment.tagCut && (exact || run.text.slice(from, from + text.length) === text);
		const found: { text: string; from: number; level: number }[] = [];
		for (let index = 0; split && index < text.length; index++) {
			const level = levels[at + index] ?? base;
			const last = found.at(-1);
			if (last?.level === level) last.text += text[index];
			else found.push({ text: text[index]!, from: index, level });
		}
		if (found.length < 2) {
			const level = found[0]?.level ?? leadingLevel(levels, at, text) ?? base;
			if (overridden(text, level, run)) fragment.bidiOverride = true;
			return [{ fragment, level }];
		}
		// The pieces fill the width that the word was laid out with.
		const widths = found.map((piece) => widthOf(piece.text, fragment.runIndex));
		const natural = widths.reduce((sum, width) => sum + width, 0);
		const scale = natural ? fragment.widthPx / natural : 0;
		return found.map((piece, index) => {
			const part: LayoutFragment = {
				...fragment,
				text: piece.text,
				widthPx: widths[index]! * scale,
				...(exact && {
					sourceStart: fragment.sourceStart! + piece.from,
					sourceEnd: fragment.sourceStart! + piece.from + piece.text.length,
				}),
			};
			if (index < found.length - 1) delete part.kernAfterPx;
			if (overridden(piece.text, piece.level, run)) part.bidiOverride = true;
			return { fragment: part, level: piece.level };
		});
	}

	return (fragments) => {
		const line = fragments.flatMap(pieces);
		// L1: the spaces at the end of a line have the paragraph's direction.
		for (let index = line.length - 1; index >= 0; index--) {
			const { fragment } = line[index]!;
			if (fragment.object || fragment.contentControlTag || fragment.text.trim()) break;
			line[index]!.level = base;
		}
		// A line of a left-to-right paragraph without other text is as if the paragraph had none.
		if (line.every(({ level }) => !level)) return fragments;
		for (const { fragment, level } of line) fragment.bidiDirection = level % 2 ? 'rtl' : 'ltr';
		const order = bidiVisualOrder(line.map(({ level }) => level));
		if (line.length === fragments.length && order.every((from, index) => from === index))
			return fragments;
		let x = fragments[0]!.xPx;
		return order.map((from) => {
			const { fragment } = line[from]!;
			fragment.xPx = x;
			x += fragment.widthPx;
			return fragment;
		});
	};
}

/** The parts of a line between its tabs and pictures; `starts` are the fragments after a picture. */
function separateParts(
	fragments: readonly LayoutFragment[],
	starts: readonly number[] = [],
): LayoutFragment[][] {
	const parts: LayoutFragment[][] = [[]];
	let nextStart = 0;
	for (const [index, fragment] of fragments.entries()) {
		if (starts[nextStart] === index) {
			nextStart++;
			parts.push([]);
		}
		if (fragment.tab) parts.push([]);
		else parts.at(-1)!.push(fragment);
	}
	return parts.filter((part) => part.length);
}

const byPlace = (parts: LayoutFragment[][], fragments: readonly LayoutFragment[]) =>
	[...parts.flat(), ...fragments.filter((fragment) => fragment.tab)].sort((a, b) => a.xPx - b.xPx);

/** Orders a line with tabs or past pictures: they separate its text, so each part keeps its place. */
export const orderSeparatedLine = (
	fragments: readonly LayoutFragment[],
	order: LineOrder,
	starts?: readonly number[],
): LayoutFragment[] => byPlace(separateParts(fragments, starts).map(order), fragments);

/** Mirrors such a line across its width; the text of each part keeps its visual order. */
export function mirrorSeparatedLine(
	fragments: readonly LayoutFragment[],
	widthPx: number,
	order: LineOrder,
	starts?: readonly number[],
): LayoutFragment[] {
	const parts = separateParts(fragments, starts).map((part) => {
		const endPx = part.reduce((end, item) => Math.max(end, item.xPx + item.widthPx), -Infinity);
		let x = widthPx - endPx;
		for (const fragment of part) {
			fragment.xPx = x;
			x += fragment.widthPx;
		}
		return order(part);
	});
	for (const fragment of fragments)
		if (fragment.tab) fragment.xPx = widthPx - fragment.xPx - fragment.widthPx;
	return byPlace(parts, fragments);
}
