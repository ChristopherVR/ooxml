import type { VisioText, VisioTextRun } from 'ooxml-core/visio';
import {
	runBaselineShift,
	runDisplaySize,
	visioBoxPath,
	visioVerticalLetters,
	type VisioLinePart,
	type VisioVerticalLetters,
} from 'ooxml-core/visio/ui';
import { note } from './render-silhouette';
import { svgElement } from './render-svg';
import { measureVerticalText } from './text-layout';
import { appendRuns, partElement, runFromLeft, stretchedAt } from './text-row';

/** Turns the box of a vertical text block, in which its lines run from the left, to where it is. */
export const verticalPlace = (text: VisioText): string => `matrix(0 1 -1 0 ${text.width} 0)`;

/** Fonts that have their forms for vertical text for one language only, such as SimSun. */
const CHINESE = /^(n?simsun|simhei|dengxian|fangsong|kaiti|(p?mingliu))/i;
/** The forms a font has for vertical text: brackets, dashes, commas, small kana and arrows. */
function takeForms(element: SVGElement, { fontFamily }: VisioTextRun): void {
	element.style.fontFeatureSettings = '"vert"';
	element.setAttribute('data-pdf-vertical', 'true');
	const chinese = CHINESE.exec(fontFamily.trim());
	if (chinese) element.setAttribute('lang', chinese[2] ? 'zh-Hant' : 'zh-Hans');
}

/** Upright characters below each other, turned back against the box they are in. */
function uprightLetters(
	node: SVGElement,
	text: VisioText,
	part: VisioLinePart,
	{ run, text: letters, x, y, step, baseline }: VisioVerticalLetters,
	lines: boolean,
): SVGElement {
	const place = svgElement('g');
	place.setAttribute('transform', `translate(${x} ${y}) rotate(-90) scale(1 ${part.scale})`);
	const element = node.cloneNode(false) as SVGElement;
	element.setAttribute('direction', 'ltr');
	takeForms(element, run);
	const { letterSpacing: _, ...plain } = run;
	const characters = letters.match(/\P{M}\p{M}*|\p{M}+/gu) ?? [];
	for (const [index, letter] of characters.entries()) {
		const row = svgElement('tspan');
		row.setAttribute('x', '0');
		row.setAttribute('y', String((baseline + index * step) / part.scale));
		row.setAttribute('text-anchor', 'start');
		appendRuns(row, [{ ...plain, text: letter }], text, { lines, shift: () => 0 });
		element.append(row);
	}
	const size = runDisplaySize(run);
	const length = (step * characters.length) / part.scale;
	place.append(note(element, { frame: () => visioBoxPath([0, 0, size, length]) }));
	return place;
}

/**
 * A part of a line of vertical text in the turned box, `middle` being that of its line: Latin letters lie
 * along the line, Chinese, Japanese and Korean ones stand upright (`vertical-text-native.md`).
 */
export function verticalPart(
	node: SVGElement,
	text: VisioText,
	part: VisioLinePart,
	middle: number,
	lines: boolean,
	space?: SVGElement,
): SVGElement[] {
	const letters = visioVerticalLetters(part, measureVerticalText);
	if (part.rtl) {
		const baselines = new Map(letters.map(({ run, y }) => [run, y]));
		const shift = (run: VisioLinePart['runs'][number]) =>
			baselines.get(run) ?? runBaselineShift(run);
		return [partElement(node, text, part, middle, lines, space, shift)];
	}
	return letters.map((piece, index) => {
		const at = { ...piece, y: middle + piece.y };
		const ending = index === letters.length - 1 ? space : undefined;
		if (piece.upright) {
			const upright = uprightLetters(node, text, part, at, lines);
			if (ending) upright.querySelector('text')!.append(ending);
			return upright;
		}
		const row = svgElement('tspan');
		row.setAttribute('x', '0');
		row.setAttribute('y', '0');
		row.setAttribute('text-anchor', 'start');
		if (part.wordSpacing) row.setAttribute('word-spacing', String(part.wordSpacing / part.scale));
		const run = { ...piece.run, text: piece.text };
		runFromLeft(row, [run]);
		const { letterSpacing } = part;
		appendRuns(row, [run], text, { letterSpacing, lines, shift: () => 0 });
		if (ending) row.append(ending);
		const element = node.cloneNode(false) as SVGElement;
		element.setAttribute('direction', 'ltr');
		if (piece.forms) takeForms(element, piece.run);
		element.append(row);
		const place = stretchedAt(at.x, at.y, part.scale);
		const width = (piece.step * Array.from(piece.text).length) / part.scale;
		const frame = () => visioBoxPath([0, -0.65 * text.fontSize, width, 0]);
		place.append(note(element, { frame }));
		return place;
	});
}
