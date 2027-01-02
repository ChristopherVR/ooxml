import {
	hasLetterLine,
	isPlainLine,
	placeVisioLine,
	runBaselineShift,
	runDisplaySize,
	visioBoxPath,
	visioLetterLines,
	visioVerticalLetters,
	type VisioLinePart,
	type VisioVerticalLetters,
} from 'ooxml-core/visio/ui';
import { visioCasedPieces, type VisioText, type VisioTextRun } from 'ooxml-core/visio';
import { visioFontStack } from './font-stack';
import type { PositionedLine } from './paragraph-layout';
import { note } from './render-silhouette';
import { safeColor, svgElement } from './render-svg';
import {
	TextLayoutBudgetError,
	madeBoldExtra,
	measureBrowserText,
	measureVerticalText,
	type TextLayoutBudget,
} from './text-layout';

/** The lines of a run as a browser draws them, where they are not measured. */
function browserLines(run: VisioTextRun): string {
	const lines = [
		run.underline || run.doubleUnderline ? 'underline' : '',
		run.overline ? 'overline' : '',
		run.strikethrough || run.doubleStrikethrough ? 'line-through' : '',
		run.doubleUnderline || run.doubleStrikethrough ? 'double' : '',
	];
	return lines.filter(Boolean).join(' ');
}

/** Whether letters are drawn with the browser's own lines, and what drawing them may cost. */
export interface LetterDrawing {
	lines: boolean;
	budget: TextLayoutBudget;
}
/** How the runs of a row are drawn: with what added to each letter and with which lines. */
interface RunDrawing extends LetterDrawing {
	letterSpacing?: number;
	/** The baseline of a run below that of the row. */
	shift?: (run: VisioTextRun) => number;
}

/**
 * The pieces of a run that are drawn in one size: small capitals are capitals, the lowercase letters
 * at 0.8 of the size of the run. All of them are where there is no room for a span each.
 */
function sizedPieces(run: VisioTextRun, budget: TextLayoutBudget) {
	const pieces = visioCasedPieces(run.text, run);
	if (pieces.length < 2 || budget.takeFragments(pieces.length - 1)) return pieces;
	return [
		{
			text: pieces.map((piece) => piece.text).join(''),
			scale: pieces.reduce((least, { scale }) => Math.min(least, scale), 1),
		},
	];
}

/** The run spans of one row of text, with super- and subscript baseline shifts. */
export function appendRuns(
	row: SVGElement,
	runs: readonly VisioTextRun[],
	text: VisioText,
	{ letterSpacing = 0, lines, budget, shift: shiftOf = runBaselineShift }: RunDrawing,
): void {
	let shift = 0;
	for (const run of runs) {
		for (const piece of sizedPieces(run, budget)) {
			const span = svgElement('tspan');
			span.textContent = piece.text;
			span.setAttribute('font-family', visioFontStack(run.fontFamily, run.fallbackFont));
			const size = runDisplaySize(run) * piece.scale;
			span.setAttribute('font-size', String(size));
			// The letters of a scaled run are drawn in a stretched text element, the spacing is not scaled.
			const spacing =
				((run.letterSpacing ?? 0) + letterSpacing) / (run.fontScale ?? 1) -
				madeBoldExtra(run) * size;
			if (spacing) span.setAttribute('letter-spacing', String(spacing));
			// Super/subscript: relative dy moves the baseline and the next run moves it back.
			const target = shiftOf(run);
			if (target !== shift) span.setAttribute('dy', String(target - shift));
			shift = target;
			span.setAttribute('fill', safeColor(run.color));
			span.setAttribute('fill-opacity', String(run.opacity ?? text.opacity ?? 1));
			if (run.bold) span.setAttribute('font-weight', 'bold');
			if (run.italic) span.setAttribute('font-style', 'italic');
			if (lines && hasLetterLine(run)) span.setAttribute('text-decoration', browserLines(run));
			row.append(span);
		}
	}
}

/**
 * Draws in `group` the lines at the letters of a line of text with its baseline at `y`, or its middle
 * where the text is vertical. It returns
 * whether the letters are left to have the browser's own: there is no room to measure them.
 */
export function drawLetterLines(
	parts: readonly Omit<VisioLinePart, 'scale' | 'last'>[],
	text: VisioText,
	group: SVGElement,
	budget: TextLayoutBudget,
	y: number,
	edge?: number,
): boolean {
	if (!parts.some((part) => part.runs.some(hasLetterLine))) return false;
	let lines: ReturnType<typeof visioLetterLines>;
	try {
		const measure = (value: string, run: VisioTextRun) =>
			budget.measure(value, run, text.vertical ? measureVerticalText : measureBrowserText);
		lines = visioLetterLines(parts, measure, edge, text.vertical);
		budget.reserveFragment(lines.length);
	} catch (error) {
		if (error instanceof TextLayoutBudgetError) return true;
		throw error;
	}
	for (const { kind, run, ...box } of lines) {
		const line = svgElement('rect');
		line.setAttribute('class', kind);
		line.setAttribute('x', String(box.x));
		line.setAttribute('y', String(y + box.y));
		line.setAttribute('width', String(box.width));
		line.setAttribute('height', String(box.height));
		line.setAttribute('fill', safeColor(run.color));
		line.setAttribute('fill-opacity', String(run.opacity ?? text.opacity ?? 1));
		group.append(line);
	}
	return false;
}

/**
 * The place of a stretched text element, whose letters start at 0. It is a group around the element,
 * not a transform of the element itself, which a glow repeats by reference with its transform.
 */
export function stretchedAt(x: number, y: number | string, scale: number): SVGElement {
	const place = svgElement('g');
	place.setAttribute('transform', `translate(${x} ${y}) scale(${scale} 1)`);
	return place;
}

/** Arabic digits and commas, which a browser orders by the letters around them and Visio does not. */
const ARABIC_NUMBERS = /[\u0600-\u0605\u060c\u0660-\u066c\u06dd\u06f0-\u06f9]/;
/** Makes a row without right-to-left letters run from the left. */
export function runFromLeft(row: SVGElement, runs: readonly VisioTextRun[]): void {
	row.setAttribute('direction', 'ltr');
	if (runs.some((run) => ARABIC_NUMBERS.test(run.text)))
		row.setAttribute('unicode-bidi', 'bidi-override');
}

/** A part of a line, and the pieces it is drawn in where the text is vertical. */
export interface DrawnPart extends VisioLinePart {
	letters?: VisioVerticalLetters[];
}

/** Whether the parts of a line need text elements of their own (`partElement`, `verticalPart`). */
export const drawnApart = (parts: readonly DrawnPart[]): boolean =>
	parts.some((part) => part.letters || part.scale !== 1 || part.rtl);

/**
 * What parts cost to draw, a fragment for each two or three elements: two for a text element of its own,
 * and one for each upright character in it or for a part that needs none.
 */
const costOf = (parts: readonly DrawnPart[]): number =>
	drawnApart(parts)
		? parts.reduce((sum, { rtl, letters }) => {
				const pieces = (!rtl && letters) || [{ upright: undefined, text: '' }];
				return pieces.reduce(
					(all, piece) => all + 2 + (piece.upright ? piece.text.length : 0),
					sum,
				);
			}, 0)
		: parts.length;

/**
 * The parts of a line that the browser cannot place by itself, or nothing where it can, or has to
 * because there is no room to draw them.
 */
export function partsOf(
	line: PositionedLine,
	budget: TextLayoutBudget,
	vertical = false,
): DrawnPart[] | undefined {
	if (!vertical && isPlainLine(line)) return undefined;
	const measure = (value: string, run: VisioTextRun) =>
		budget.measure(value, run, vertical ? measureVerticalText : measureBrowserText);
	try {
		const parts: DrawnPart[] = placeVisioLine({ ...line, room: line.availableWidth }, measure);
		if (vertical) for (const part of parts) part.letters = visioVerticalLetters(part, measure);
		budget.reserveFragment(costOf(parts));
		return parts;
	} catch (error) {
		if (error instanceof TextLayoutBudgetError) return undefined;
		throw error;
	}
}

/**
 * A part of a line in a text element of its own, a copy of `node`: SVG can only stretch a whole one
 * (Char.FontScale), and orders the letters of two directions within one by another rule than Visio.
 */
export function partElement(
	node: SVGElement,
	text: VisioText,
	part: VisioLinePart,
	y: number,
	drawing: LetterDrawing,
	space?: SVGElement,
	shift?: RunDrawing['shift'],
): SVGElement {
	const row = svgElement('tspan');
	row.setAttribute('x', String(part.rtl ? part.width / part.scale : 0));
	row.setAttribute('y', '0');
	row.setAttribute('text-anchor', 'start');
	if (part.wordSpacing) row.setAttribute('word-spacing', String(part.wordSpacing / part.scale));
	if (!part.rtl) runFromLeft(row, part.runs);
	appendRuns(row, part.runs, text, {
		...drawing,
		letterSpacing: part.letterSpacing,
		...(shift && { shift }),
	});
	if (space) row.append(space);
	const element = node.cloneNode(false) as SVGElement;
	// On the element itself: a space at the end goes by the direction of that, not of the row.
	element.setAttribute('direction', part.rtl ? 'rtl' : 'ltr');
	element.append(row);
	const frame = () => visioBoxPath([0, -0.65 * text.fontSize, part.width / part.scale, 0]);
	const place = stretchedAt(part.x, y, part.scale);
	place.append(note(element, { frame }));
	return place;
}
