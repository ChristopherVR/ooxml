import {
	hasLetterLine,
	isPlainLine,
	placeVisioLine,
	runBaselineShift,
	runDisplaySize,
	visioBoxPath,
	visioLetterLines,
	type VisioLinePart,
} from 'ooxml-core/visio/ui';
import { visioCasedPieces, type VisioText, type VisioTextRun } from 'ooxml-core/visio';
import { visioFontStack } from './font-stack';
import type { PositionedLine } from './paragraph-layout';
import { note } from './render-silhouette';
import { safeColor, svgElement } from './render-svg';
import {
	TextLayoutBudgetError,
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

/** How the runs of a row are drawn: what is added to each letter, and whether with their lines. */
interface RunDrawing {
	letterSpacing?: number;
	lines: boolean;
	/** The baseline of a run below that of the row. */
	shift?: (run: VisioTextRun) => number;
}

/** The run spans of one row of text, with super- and subscript baseline shifts. */
export function appendRuns(
	row: SVGElement,
	runs: readonly VisioTextRun[],
	text: VisioText,
	{ letterSpacing = 0, lines, shift: shiftOf = runBaselineShift }: RunDrawing,
): void {
	let shift = 0;
	for (const run of runs) {
		// Small caps: capitals, the lowercase letters of the run at 0.8 of its size (one span each).
		for (const piece of visioCasedPieces(run.text, run)) {
			const span = svgElement('tspan');
			span.textContent = piece.text;
			span.setAttribute('font-family', visioFontStack(run.fontFamily));
			span.setAttribute('font-size', String(runDisplaySize(run) * piece.scale));
			// The letters of a scaled run are drawn in a stretched text element, the spacing is not scaled.
			const spacing = (run.letterSpacing ?? 0) + letterSpacing;
			if (spacing) span.setAttribute('letter-spacing', String(spacing / (run.fontScale ?? 1)));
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

/** The parts of a line the browser cannot place by itself, or nothing where it can (or must). */
export function partsOf(
	line: PositionedLine,
	budget: TextLayoutBudget,
	vertical = false,
): VisioLinePart[] | undefined {
	if (!vertical && isPlainLine(line)) return undefined;
	const measure = vertical ? measureVerticalText : measureBrowserText;
	try {
		const parts = placeVisioLine({ ...line, room: line.availableWidth }, measure);
		for (const _ of parts) budget.reserveFragment();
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
	lines: boolean,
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
		letterSpacing: part.letterSpacing,
		lines,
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
