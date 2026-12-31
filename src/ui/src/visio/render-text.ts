import { countSpaces, isPlainLine, visioBoxPath, type VisioBox } from 'ooxml-core/visio/ui';
import type { VisioText } from 'ooxml-core/visio';
import { visioFontStack } from './font-stack';
import { note } from './render-silhouette';
import { matrix, safeColor, svgElement } from './render-svg';
import {
	appendRuns,
	drawLetterLines,
	drawnApart,
	partElement,
	partsOf,
	runFromLeft,
	stretchedAt,
} from './text-row';
import { verticalPart, verticalPlace } from './vertical-row';
import { createTextLayoutBudget, type TextLayoutBudget } from './text-layout';
import { layoutParagraphs, type ParagraphLayout, type PositionedLine } from './paragraph-layout';

/** Where a line of text begins and ends. */
function lineEnds(line: ParagraphLayout['lines'][number]): [start: number, end: number] {
	const x = line.x - { start: 0, middle: line.span / 2, end: line.span }[line.anchor];
	return [x, x + line.span];
}

/** The boxes of the letters of each line, about as high as they are, as path data. */
const linesPath = (lines: readonly PositionedLine[], top: number, size: number): string =>
	lines
		.map((line) => {
			const [start, end] = lineEnds(line);
			return visioBoxPath([start, top + line.y - 0.65 * size, end, top + line.y]);
		})
		.join(' ');

/** The whole block: as wide as its widest line, all its lines high. */
function blockOf({ lines, height, top }: ParagraphLayout): VisioBox {
	let left = Infinity,
		right = -Infinity;
	for (const [start, end] of lines.map(lineEnds)) {
		left = Math.min(left, start);
		right = Math.max(right, end);
	}
	return [left, top, right, top + height];
}
/** One rectangle behind the whole block. */
function appendBackground(
	group: SVGElement,
	text: VisioText,
	[left, top, right, bottom]: VisioBox,
): void {
	const rectangle = svgElement('rect');
	rectangle.setAttribute('x', String(left));
	rectangle.setAttribute('y', String(top));
	rectangle.setAttribute('width', String(right - left));
	rectangle.setAttribute('height', String(bottom - top));
	rectangle.setAttribute('fill', safeColor(text.backgroundColor!));
	rectangle.setAttribute('fill-opacity', String(text.backgroundOpacity ?? 1));
	group.append(rectangle);
}
/** The flips of a shape and all groups around it. */
export interface TextFlip {
	x: boolean;
	y: boolean;
}
export const NO_FLIP: TextFlip = { x: false, y: false };

/** Said when a page has more text than is laid out for it: the rest is not drawn. */
export const TEXT_OMITTED =
	'Text was omitted because it exceeded the safe layout complexity limit.';
/** Said when a page has more text than is drawn letter by letter: the browser places the rest. */
const TEXT_SIMPLIFIED =
	'Some text is drawn more simply than in Visio because the page has too much of it.';
/** Browser-font layout is approximate until compared with the licensed Visio reference corpus. */
export function renderText(
	text: VisioText,
	warnings: Set<string>,
	budget: TextLayoutBudget = createTextLayoutBudget(),
	flip: TextFlip = NO_FLIP,
): SVGGElement {
	const group = svgElement('g');
	// The text block moves with a flipped shape, its letters do not: they are flipped back about its middle.
	const across = flip.x ? `${text.width}` : '0',
		down = flip.y ? '0' : `${text.height}`;
	group.setAttribute(
		'transform',
		`${matrix(text.transform)} translate(${across} ${down}) scale(${flip.x ? -1 : 1} ${flip.y ? 1 : -1})${text.vertical ? ` ${verticalPlace(text)}` : ''}`,
	);
	const behind = svgElement('g');
	// Hidden and left out wherever `text` is (`task-pane.css`, `shapes-document.ts`).
	const letterLines = svgElement('g');
	letterLines.setAttribute('class', 'letter-lines');
	const node = svgElement('text');
	node.style.whiteSpace = 'pre';
	// Painted as measured (`measureBrowserText`): plain advances, as Visio draws text.
	node.style.fontKerning = 'none';
	node.style.fontVariantLigatures = 'none';
	node.setAttribute('font-family', visioFontStack(text.fontFamily, text.fallbackFont));
	node.setAttribute('font-size', String(text.fontSize));
	node.setAttribute('fill', safeColor(text.color));
	const effects = [
		text.shadow ? 'drop-shadow(1px 1px 1px #0008)' : '',
		text.glow ? 'drop-shadow(0 0 2px #ffc000)' : '',
	].filter(Boolean);
	// The outline and effects of the letters are those of their lines too.
	for (const part of [node, letterLines]) {
		if (text.outline) {
			part.setAttribute('stroke', safeColor(text.outline));
			part.setAttribute('stroke-width', String(1 / 72));
			part.setAttribute('stroke-linejoin', 'round');
			part.setAttribute('paint-order', 'stroke fill');
		}
		if (effects.length) part.style.filter = effects.join(' ');
	}
	let layout: ReturnType<typeof layoutParagraphs>;
	try {
		layout = layoutParagraphs(text, undefined, budget);
	} catch {
		warnings.add(TEXT_OMITTED);
		return group;
	}
	/** The text in reading order: elements with the rows of some lines, and the parts of others. */
	const content: SVGElement[] = [];
	let rows: SVGElement | undefined;
	let lines: PositionedLine[] = [];
	const addRow = (line: PositionedLine, row: SVGElement) => {
		if (!rows) {
			const own: PositionedLine[] = (lines = []);
			const frame = () => linesPath(own, layout.top, text.fontSize);
			content.push((rows = note(node.cloneNode(false) as SVGElement, { frame })));
		}
		if (lines.at(-1) !== line) lines.push(line);
		rows.append(row);
	};
	const y = layout.top;
	/** What is left for drawing it, apart from laying it out. */
	const room = budget.drawing.forShape();
	const block = blockOf(layout);
	if (text.backgroundColor) appendBackground(behind, text, block);
	for (const line of layout.lines) {
		const parts = partsOf(line, room, text.vertical);
		// The letters of vertical text are placed from the middle of their line.
		const lineY = y + (text.vertical ? line.top + line.height / 2 : line.y);
		const first = line.runs[0];
		/** The baseline of a whole row and of a bullet, which lies beside the middle of a vertical line. */
		const baselineOf = (size: number) =>
			lineY + (text.vertical ? (first?.letterLines?.[5] ?? 0.251) * size : 0);
		// Only a left-aligned line keeps the spaces at its end, and Visio draws no line below those.
		const edge = line.align === 'left' && line.direction === 'ltr' ? line.x + line.width : Infinity;
		let [left, right] = lineEnds(line);
		// A space at the end keeps the words on both sides of the break apart in a copy, a search or a
		// screen reader.
		const space = line.trimmed ? svgElement('tspan') : undefined;
		if (space) space.textContent = ' ';
		if (parts) {
			// The bullet goes by the edge that the first of the text is at, which need not be drawn first.
			if (parts.length && line.runs.some((run) => run.text.includes('\t'))) {
				left = Math.min(...parts.map((part) => part.x));
				right = Math.max(...parts.map((part) => part.x + part.width));
			}
			const apart = drawnApart(parts);
			if (apart) rows = undefined;
			const lines = drawLetterLines(parts, text, letterLines, room, lineY, edge);
			const drawing = { lines, budget: room };
			for (const part of parts) {
				if (text.vertical) {
					const own = verticalPart(node, text, part, lineY, drawing, part.last ? space : undefined);
					content.push(...own);
					continue;
				}
				if (apart) {
					content.push(
						partElement(node, text, part, lineY, drawing, part.last ? space : undefined),
					);
					continue;
				}
				const segment = svgElement('tspan');
				segment.setAttribute('x', String(part.x));
				segment.setAttribute('y', String(lineY));
				runFromLeft(segment, part.runs);
				segment.setAttribute('text-anchor', 'start');
				if (part.wordSpacing) segment.setAttribute('word-spacing', String(part.wordSpacing));
				appendRuns(segment, part.runs, text, { ...drawing, letterSpacing: part.letterSpacing });
				if (space && part.last) segment.append(space);
				addRow(line, segment);
			}
		} else {
			// A browser takes seconds to order many lines of two directions within one text element.
			if (!isPlainLine(line)) rows = undefined;
			const spaces = line.align === 'justify' && !line.last ? countSpaces(line.runs) : 0;
			const wordSpacing = spaces ? Math.max(0, (line.availableWidth - line.width) / spaces) : 0;
			const whole = { runs: line.runs, x: left, width: right - left, rtl: false };
			const lines = drawLetterLines(
				[{ ...whole, wordSpacing, letterSpacing: 0 }],
				text,
				letterLines,
				room,
				lineY,
			);
			const rowY = String(baselineOf(first?.fontSize ?? text.fontSize));
			const row = svgElement('tspan');
			row.setAttribute('x', String(line.x));
			row.setAttribute('y', rowY);
			runFromLeft(row, line.runs);
			row.setAttribute('text-anchor', line.anchor);
			if (spaces) row.setAttribute('word-spacing', String(wordSpacing));
			appendRuns(row, line.runs, text, { lines, budget: room });
			addRow(line, row);
			if (space) {
				// A place of its own keeps it out of the alignment.
				space.setAttribute('x', String(right));
				space.setAttribute('y', rowY);
				space.setAttribute('text-anchor', 'start');
				addRow(line, space);
			}
		}
		if (line.bullet) {
			const bullet = svgElement('text');
			bullet.textContent = line.bullet.text;
			bullet.style.fontKerning = 'none';
			const { gap, fontScale } = line.bullet;
			// A right-to-left paragraph has its bullet at the other side.
			const rtl = line.direction === 'rtl';
			const at = rtl ? right + gap : left - gap;
			const bulletY = baselineOf(line.bullet.fontSize);
			let place: SVGElement = behind;
			if (fontScale) {
				place = stretchedAt(at, bulletY, fontScale);
				behind.append(place);
			} else {
				bullet.setAttribute('x', String(at));
				bullet.setAttribute('y', String(bulletY));
			}
			if (rtl) bullet.setAttribute('text-anchor', 'end');
			bullet.setAttribute('font-family', visioFontStack(line.bullet.fontFamily));
			bullet.setAttribute('font-size', String(line.bullet.fontSize));
			bullet.setAttribute('fill', safeColor(line.bullet.color));
			bullet.setAttribute('fill-opacity', String(line.bullet.opacity ?? 1));
			if (line.bullet.bold) bullet.setAttribute('font-weight', 'bold');
			if (line.bullet.italic) bullet.setAttribute('font-style', 'italic');
			place.append(bullet);
		}
	}
	if (room.exhausted) warnings.add(TEXT_SIMPLIFIED);
	warnings.add(
		'Text metrics and automatic wrapping use browser fonts; lines can break elsewhere when a font is missing.',
	);
	if (layout.overflows) warnings.add('Text exceeds its saved text-box height.');
	group.append(behind);
	group.append(...(content.length ? content : [node]));
	// Visio draws these last.
	if (letterLines.firstChild) group.append(letterLines);
	return note(group, { block });
}
