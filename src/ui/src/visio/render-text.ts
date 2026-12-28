import { visioBoxPath, visioScaleParts, type VisioBox } from 'ooxml-core/visio/ui';
import { visioCasedPieces, type VisioText, type VisioTextRun } from 'ooxml-core/visio';
import { visioFontStack } from './font-stack';
import { note } from './render-silhouette';
import { matrix, safeColor, svgElement } from './render-svg';
import {
	createTextLayoutBudget,
	measureBrowserText,
	type MeasureText,
	type TextLayoutBudget,
} from './text-layout';
import { levelUnderlines } from './raised-underline';
import { layoutParagraphs, type ParagraphLayout } from './paragraph-layout';
import { layoutTabbedLine } from './tab-layout';
import { runBaselineShift, runDisplaySize } from './text-run-style';

/** The run spans of one row of text, with super- and subscript baseline shifts. */
function appendRuns(
	row: SVGElement,
	runs: readonly VisioTextRun[],
	text: VisioText,
	underlined?: ReadonlySet<VisioTextRun>,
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
			if (run.letterSpacing)
				span.setAttribute('letter-spacing', String(run.letterSpacing / (run.fontScale ?? 1)));
			// Super/subscript: relative dy moves the baseline and the next run moves it back.
			const target = runBaselineShift(run);
			if (target !== shift) span.setAttribute('dy', String(target - shift));
			shift = target;
			span.setAttribute('fill', safeColor(run.color));
			span.setAttribute('fill-opacity', String(run.opacity ?? text.opacity ?? 1));
			if (run.bold) span.setAttribute('font-weight', 'bold');
			if (run.italic) span.setAttribute('font-style', 'italic');
			const underline = run.underline && !underlined?.has(run);
			if (underline || run.strikethrough)
				span.setAttribute(
					'text-decoration',
					underline ? (run.strikethrough ? 'underline line-through' : 'underline') : 'line-through',
				);
			row.append(span);
		}
	}
}

/** Letters that a browser can place in another order than they are stored in. */
const RTL = /[\u200f\u0590-\u08ff\ufb1d-\ufdff\ufe70-\ufefc]/;

/**
 * Draws in `under` the lines that `levelUnderlines` finds for a row that starts at `x`, and returns
 * the runs that need no line of their own.
 */
function joinUnderlines(
	runs: readonly VisioTextRun[],
	text: VisioText,
	under: SVGElement,
	budget: TextLayoutBudget,
	{ x, y, wordSpacing, edge }: { x: number; y: number; wordSpacing?: number; edge: number },
): ReadonlySet<VisioTextRun> | undefined {
	if (!runs.some((run) => run.underline && run.position) || runs.some((run) => RTL.test(run.text)))
		return undefined;
	let level: ReturnType<typeof levelUnderlines>;
	try {
		const measure: MeasureText = (value, run) => budget.measure(value, run, measureBrowserText);
		level = levelUnderlines(runs, measure, wordSpacing, edge);
	} catch {
		// Without room to measure, the letters keep their own lines.
		return undefined;
	}
	for (const { run, ...box } of level.rectangles) {
		const line = svgElement('rect');
		line.setAttribute('class', 'underline');
		line.setAttribute('x', String(x + box.x));
		line.setAttribute('y', String(y + box.y));
		line.setAttribute('width', String(box.width));
		line.setAttribute('height', String(box.height));
		line.setAttribute('fill', safeColor(run.color));
		line.setAttribute('fill-opacity', String(run.opacity ?? text.opacity ?? 1));
		under.append(line);
	}
	return level.covered;
}

/** Where a line of text begins and ends. */
function lineEnds(line: ParagraphLayout['lines'][number]): [start: number, end: number] {
	const x = line.x - { start: 0, middle: line.span / 2, end: line.span }[line.anchor];
	return [x, x + line.span];
}

/** The boxes of the letters of each line, about as high as they are, as path data. */
const linesPath = ({ lines, top }: ParagraphLayout, size: number): string =>
	lines
		.map((line) => {
			const [start, end] = lineEnds(line);
			return visioBoxPath([start, top + line.y - 0.65 * size, end, top + line.y]);
		})
		.join(' ');

const spacesIn = (runs: readonly VisioTextRun[]): number =>
	runs.reduce((count, run) => count + (run.text.match(/\s/gu)?.length ?? 0), 0);

/**
 * The place of a stretched text element, whose letters start at 0. It is a group around the element,
 * not a transform of the element itself, which a glow repeats by reference with its transform.
 */
function stretchedAt(x: number, y: number | string, scale: number): SVGElement {
	const place = svgElement('g');
	place.setAttribute('transform', `translate(${x} ${y}) scale(${scale} 1)`);
	return place;
}

interface ScaledRow {
	/** The left edge and the baseline. */
	x: number;
	y: number;
	/** The width of a right-to-left line, which counts the spaces that hang at its end. */
	width?: number;
	direction: 'ltr' | 'rtl';
	wordSpacing?: number;
	/** The width to spread the characters over (distributed text). */
	fill?: number;
	/** The runs whose underline is drawn already. */
	underlined?: ReadonlySet<VisioTextRun> | undefined;
}
/**
 * A row with condensed or expanded letters (Char.FontScale). SVG can only stretch a whole text
 * element, so neighbouring runs of one scale get an element of their own, a copy of `node`.
 */
function scaledRow(
	node: SVGElement,
	runs: readonly VisioTextRun[],
	text: VisioText,
	{ x, y, width = 0, direction, wordSpacing = 0, fill, underlined }: ScaledRow,
): SVGElement[] {
	const parts = visioScaleParts(runs, direction).map((part) => ({
		...part,
		width: part.runs.reduce((sum, run) => sum + measureBrowserText(run.text, run), 0),
		characters: part.runs.reduce((sum, run) => sum + Array.from(run.text).length, 0),
	}));
	const total = (key: 'width' | 'characters') => parts.reduce((sum, part) => sum + part[key], 0);
	const spread =
		fill === undefined ? 0 : (fill - total('width')) / Math.max(1, total('characters'));
	const advances = parts.map(
		(part) => part.width + spacesIn(part.runs) * wordSpacing + part.characters * spread,
	);
	// The spaces that hang come last in reading order: left of letters that run from the right.
	const hanging = Math.max(0, width - advances.reduce((sum, advance) => sum + advance, 0));
	const last = runs.reduce((sum, run) => sum + run.text.length, 0);
	let left = x;
	return parts.map((part, index) => {
		const advance = advances[index]!;
		if (part.rtl && part.end === last) left += hanging;
		const row = svgElement('tspan');
		row.setAttribute('x', String(part.rtl ? advance / part.scale : 0));
		row.setAttribute('y', '0');
		row.setAttribute('text-anchor', 'start');
		if (wordSpacing) row.setAttribute('word-spacing', String(wordSpacing / part.scale));
		if (fill !== undefined) {
			row.setAttribute('textLength', String(advance / part.scale));
			row.setAttribute('lengthAdjust', 'spacing');
		}
		appendRuns(row, part.runs, text, underlined);
		const stretched = node.cloneNode(false) as SVGElement;
		// On the element itself: a space at the end goes by the direction of that, not of the row.
		stretched.setAttribute('direction', part.rtl ? 'rtl' : 'ltr');
		stretched.append(row);
		const frame = () => visioBoxPath([0, -0.65 * text.fontSize, advance / part.scale, 0]);
		const place = stretchedAt(left, y, part.scale);
		place.append(note(stretched, { frame }));
		left += advance + (!part.rtl && part.end === last ? hanging : 0);
		return place;
	});
}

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
		`${matrix(text.transform)} translate(${across} ${down}) scale(${flip.x ? -1 : 1} ${flip.y ? 1 : -1})`,
	);
	const behind = svgElement('g');
	// Hidden and left out wherever `text` is (`task-pane.css`, `shapes-document.ts`).
	const underlines = svgElement('g');
	underlines.setAttribute('class', 'underlines');
	const node = svgElement('text');
	node.style.whiteSpace = 'pre';
	// Painted as measured (`measureBrowserText`): plain advances, as Visio draws text.
	node.style.fontKerning = 'none';
	node.style.fontVariantLigatures = 'none';
	node.setAttribute('font-family', visioFontStack(text.fontFamily));
	node.setAttribute('font-size', String(text.fontSize));
	node.setAttribute('fill', safeColor(text.color));
	const effects = [
		text.shadow ? 'drop-shadow(1px 1px 1px #0008)' : '',
		text.glow ? 'drop-shadow(0 0 2px #ffc000)' : '',
	].filter(Boolean);
	// The outline and effects of the letters are those of the lines below them too.
	for (const part of [node, underlines]) {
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
	const stretched: SVGElement[] = [];
	const y = layout.top;
	const block = blockOf(layout);
	if (text.backgroundColor) appendBackground(behind, text, block);
	for (const line of layout.lines) {
		const tabbed = layoutTabbedLine(line);
		const lineY = String(y + line.y);
		// Only a left-aligned line keeps the spaces at its end, and Visio draws no line below those.
		const edge = line.align === 'left' && line.direction === 'ltr' ? line.x + line.width : Infinity;
		const [left, right] = lineEnds(line);
		const scaled = line.runs.some((run) => run.fontScale !== undefined);
		const spaces = line.align === 'justify' && !line.last ? spacesIn(line.runs) : 0;
		const wordSpacing = spaces ? Math.max(0, (line.availableWidth - line.width) / spaces) : 0;
		// The browser spreads the letters of a distributed line itself, so it draws their lines too.
		const underlined =
			tabbed || line.align === 'distributed'
				? undefined
				: joinUnderlines(line.runs, text, underlines, budget, {
						x: left,
						y: y + line.y,
						wordSpacing,
						edge: edge - left,
					});
		if (tabbed) {
			for (const part of tabbed) {
				const underlined = joinUnderlines(part.runs, text, underlines, budget, {
					x: part.x,
					y: y + line.y,
					edge: edge - part.x,
				});
				if (scaled) {
					const row: ScaledRow = { x: part.x, y: y + line.y, direction: 'ltr', underlined };
					stretched.push(...scaledRow(node, part.runs, text, row));
					continue;
				}
				const segment = svgElement('tspan');
				segment.setAttribute('x', String(part.x));
				segment.setAttribute('y', lineY);
				segment.setAttribute('direction', 'ltr');
				segment.setAttribute('text-anchor', 'start');
				appendRuns(segment, part.runs, text, underlined);
				node.append(segment);
			}
		} else if (scaled) {
			stretched.push(
				...scaledRow(node, line.runs, text, {
					x: left,
					y: y + line.y,
					...(line.direction === 'rtl' ? { width: line.span } : {}),
					direction: line.direction,
					wordSpacing,
					underlined,
					...(line.align === 'distributed' ? { fill: line.availableWidth } : {}),
				}),
			);
		} else {
			const row = svgElement('tspan');
			row.setAttribute('x', String(line.x));
			row.setAttribute('y', lineY);
			// The anchor is a side of the box; the letters take their direction from the text itself.
			row.setAttribute('direction', 'ltr');
			row.setAttribute('unicode-bidi', 'plaintext');
			row.setAttribute('text-anchor', line.anchor);
			if (spaces) row.setAttribute('word-spacing', String(wordSpacing));
			if (line.align === 'distributed') {
				row.setAttribute('textLength', String(line.availableWidth));
				row.setAttribute('lengthAdjust', 'spacing');
			}
			appendRuns(row, line.runs, text, underlined);
			node.append(row);
			if (line.trimmed) {
				// A place of its own keeps it out of the alignment; without it a copy, a search or a
				// screen reader joins the words on both sides of the break.
				const space = svgElement('tspan');
				space.textContent = ' ';
				space.setAttribute('x', String(right));
				space.setAttribute('y', lineY);
				space.setAttribute('text-anchor', 'start');
				node.append(space);
			}
		}
		if (line.bullet) {
			const bullet = svgElement('text');
			bullet.textContent = line.bullet.text;
			bullet.style.fontKerning = 'none';
			const { gap, fontScale } = line.bullet;
			// A right-to-left paragraph has its bullet at the other side.
			const rtl = line.direction === 'rtl';
			const at = rtl ? right + gap : (tabbed?.[0]?.x ?? left) - gap;
			let place: SVGElement = behind;
			if (fontScale) {
				place = stretchedAt(at, lineY, fontScale);
				behind.append(place);
			} else {
				bullet.setAttribute('x', String(at));
				bullet.setAttribute('y', lineY);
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
	warnings.add(
		'Text metrics and automatic wrapping use browser fonts; lines can break elsewhere when a font is missing.',
	);
	if (layout.overflows) warnings.add('Text exceeds its saved text-box height.');
	group.append(behind);
	if (underlines.firstChild) group.append(underlines);
	group.append(note(node, { frame: () => linesPath(layout, text.fontSize) }), ...stretched);
	return note(group, { block });
}
