import { hasRtlCharacters } from '../../text/index';
import { deviceGlyphAdjustments } from './pdf-static-text';
import type { PdfVectorPage } from './pdf-vector';
import { PdfFontSet } from './pdf-embedded-font';
import type { SvgTextLayer } from './pdf-svg-text-layer';
import { PDF_SYMBOL_FONT, pdfTextWidth } from './pdf-fonts';
import { resolvePdfTextFont, type PdfTextFont } from './pdf-drawing-font';
import { paintPdfText, type PdfPaintedText } from './pdf-drawing';
import { childElements, descendantElements } from './pdf-svg-dom';
import { placedLetters, type PlacedLetters } from './pdf-svg-text-places';
import {
	inherited,
	number,
	parseColor,
	PdfFallback,
	resolveCurrentColor,
	urlId,
} from './pdf-svg-style';

interface Run {
	text: string;
	/** The characters of the document; `text` holds their codes in a standard font. */
	source: string;
	/** Absent only in a text layer, for characters no font has. */
	font: PdfTextFont | undefined;
	size: number;
	color: { r: number; g: number; b: number; a: number };
	alpha: number;
	shift: number;
	underline: boolean;
	strike: boolean;
	letterSpacing: number;
	kerning?: number[];
	glyphPlacements?: number[];
	/** How many glyphs letter spacing follows. */
	count: number;
	spaces: number;
	width: number;
	glyphScale: number;
	link: string | null;
	/**
	 * A run in the Symbol font: its own text, and the lean of an italic, which that font lacks. Or
	 * the glyphs of a run that is right to left or shaped.
	 */
	own?:
		| { replacementText: { index: number; text: string }[]; skew?: number }
		| ShapedSpan['spacing']
		| undefined;
}

/** The glyphs of a span that is right to left or shaped. */
export interface ShapedSpan {
	font: PdfTextFont;
	spacing: { glyphs: readonly { glyph: number; text: string }[] };
	/** In em. */
	width: number;
	/** How many glyphs letter spacing follows: none in joined letters, which would come apart. */
	count: number;
}

const shapedSpans = new WeakMap<Element, ShapedSpan>();

/** @internal The glyphs `prepareSvgText` shaped for a span of a line in display order. */
export const shapedSpanOf = (span: Element): ShapedSpan | undefined => shapedSpans.get(span);

/**
 * Gets `svg` ready for text that is not simply written from left to right: Hebrew, Arabic and the
 * like are put in display order and joined, with the `fonts` and `familyOf` the page is drawn with, and
 * upright characters of vertical text (`data-pdf-vertical`) get the forms their font has for it.
 * Does nothing, and loads nothing, for other text.
 */
export async function prepareSvgText(
	svg: Element,
	fonts?: PdfFontSet,
	familyOf: SvgFontFamilyMapper = asWritten,
): Promise<void> {
	if (
		hasRtlCharacters(svg.textContent ?? '') ||
		descendantElements(svg).some((node) => node.getAttribute('direction') === 'rtl')
	)
		(await import('./pdf-svg-directed')).directSvgText(
			svg,
			shapedSpans,
			fonts ?? new PdfFontSet(),
			familyOf,
		);
	if (fonts && descendantElements(svg).some((node) => node.hasAttribute('data-pdf-vertical')))
		(await import('./pdf-svg-vertical')).verticalSvgText(svg, shapedSpans, fonts, familyOf);
}

/** The slope that stands in for an italic. */
const OBLIQUE = 0.2;

/** The run of a span whose characters are named by their codes in the standard Symbol font. */
function symbolFont(span: Element): PdfTextFont | undefined {
	const codes = span.getAttribute('data-pdf-symbol')?.match(/[\da-f]{2}/giu);
	return codes
		? {
				kind: 'standard',
				baseFont: PDF_SYMBOL_FONT,
				encoded: codes.map((code) => String.fromCharCode(Number.parseInt(code, 16))).join(''),
			}
		: undefined;
}

const MAX_RUNS = 100_000;

/** @internal The copy of `text` in display order that `pdf-svg-directed.ts` puts in it. */
export const directedText = (text: Element) =>
	childElements(text).find((child) => child.localName === 'text');

const tspansOf = (element: Element) =>
	childElements(element).filter((child) => child.localName === 'tspan');

/** Maps a `font-family` value to the family the PDF matches fonts by (default: as written). */
export type SvgFontFamilyMapper = (value: string) => string;

/** Paints a run of the `<text>` or `tspan` row it is in. */
export type SvgRunPainter = (page: PdfVectorPage, row: Element, run: PdfPaintedText) => void;

const asWritten: SvgFontFamilyMapper = (value) => value;

/** Baseline offset, in em, for a `dominant-baseline` other than the alphabetic default. */
function baselineShift(value: string | null): number {
	switch (value) {
		case 'middle':
		case 'central':
			return 0.35;
		case 'hanging':
		case 'text-before-edge':
		case 'text-top':
			return 0.8;
		case 'text-after-edge':
		case 'ideographic':
		case 'text-bottom':
			return -0.2;
		default:
			return 0;
	}
}

/**
 * Draw one SVG `<text>` as real PDF text, row by row (the renderer's `tspan` rows carry x, y
 * and anchor; their `tspan` children are the styled runs). The page space is y-down, so each
 * run uses a flipped text matrix. Positions inside a row use approximate standard-font widths.
 * With `layer` the same text is written invisibly in that font (`pdf-svg-text-layer.ts`).
 * `letters` paints text marked `data-letters` (`pdf-svg-letters.ts`).
 */
export function drawSvgText(
	page: PdfVectorPage,
	element: Element,
	alpha: number,
	fonts?: PdfFontSet,
	familyOf: SvgFontFamilyMapper = asWritten,
	layer?: SvgTextLayer,
	letters?: SvgRunPainter,
): void {
	// `prepareSvgText` leaves the text as it is drawn in the text itself.
	const text = directedText(element) ?? element;
	let count = 0;
	const draw = (row: Element, spans: Element[], origin?: { x: number; y: number }) => {
		const placed = spans.length === 1 && lettersOf(row, spans[0]!, fonts, familyOf, origin);
		count += placed ? placed.length : spans.length;
		if (count > MAX_RUNS) throw new PdfFallback('too much text');
		if (!placed) {
			drawRow(page, row, spans, alpha, fonts, familyOf, origin, layer, letters);
			return;
		}
		let pen = 0;
		for (const piece of placed) {
			const at = { x: piece.x ?? pen, y: piece.y };
			pen = drawRow(page, row, spans, alpha, fonts, familyOf, at, layer, letters, piece);
		}
	};
	const rows = tspansOf(text);
	if (!rows.length) {
		if (text.textContent) draw(text, [text]);
		return;
	}
	if (rows.some((row) => tspansOf(row).length)) {
		for (const row of rows) {
			const spans = tspansOf(row);
			draw(row, spans.length ? spans : [row]);
		}
		return;
	}
	// Runs that follow each other until one has a place.
	let x = number(text.getAttribute('x'));
	let y = number(text.getAttribute('y'));
	let line: Element[] = [];
	for (const span of rows) {
		if (span.hasAttribute('x') || span.hasAttribute('y')) {
			if (line.length) draw(text, line, { x, y });
			for (const run of line) y += number(run.getAttribute('dy'));
			line = [];
			x = number(span.getAttribute('x'), x);
			y = number(span.getAttribute('y'), y);
		}
		line.push(span);
	}
	draw(text, line, { x, y });
}

/** How the font of a span is chosen. */
function fontStyle(span: Element, familyOf: SvgFontFamilyMapper) {
	const weight = inherited(span, 'font-weight') ?? '';
	return {
		family: familyOf(inherited(span, 'font-family') ?? ''),
		bold: weight === 'bold' || number(weight) >= 600,
		italic: (inherited(span, 'font-style') ?? '') === 'italic',
	};
}

/**
 * The letters of `span`, the only one of `row`, if it gives each of them a place. Those written in
 * one font from left to right stay together. Not for a span fitted to a width or with glyphs of its own.
 */
function lettersOf(
	row: Element,
	span: Element,
	fonts: PdfFontSet | undefined,
	familyOf: SvgFontFamilyMapper,
	origin?: { x: number; y: number },
): PlacedLetters[] | undefined {
	const own = ['textLength', 'data-pdf-symbol', 'data-letters'];
	if (
		shapedSpans.has(span) ||
		own.some((name) => row.hasAttribute(name) || span.hasAttribute(name))
	)
		return undefined;
	const anchor = inherited(row, 'text-anchor') ?? 'start';
	const { family, bold, italic } = fontStyle(span, familyOf);
	const faces = new Map<string, unknown>();
	const faceOf = (letter: string) => {
		if (!faces.has(letter)) {
			const font = resolvePdfTextFont(letter, family, bold, italic, fonts);
			faces.set(letter, font?.kind === 'embedded' ? font.font : font?.baseFont);
		}
		return faces.get(letter);
	};
	return placedLetters(span, (a, b) => anchor === 'start' && faceOf(a) === faceOf(b), origin);
}

function linkInkBounds(run: Run): [ascent: number, descent: number, left: number] {
	if (run.font?.kind !== 'embedded') return [0.75 * run.size, 0.2 * run.size, 0];
	const font = run.font.font.font;
	let top = 0;
	let bottom = 0;
	let left = 0;
	let first = true;
	for (const character of run.text) {
		const outline = font.outline(font.glyphFor(character.codePointAt(0)!));
		if (outline.byteLength < 10) continue;
		const header = new DataView(outline.buffer, outline.byteOffset, 10);
		if (first) left = header.getInt16(2);
		first = false;
		top = Math.max(top, header.getInt16(8));
		bottom = Math.min(bottom, header.getInt16(4));
	}
	const scale = run.size / font.unitsPerEm;
	return [(top || font.capHeight || font.ascent) * scale, -bottom * scale, left * scale];
}

function paintRotatedGlyphs(
	page: PdfVectorPage,
	run: Run,
	x: number,
	y: number,
	grid: number,
	deviceFontSize: number,
	rotation: number,
): boolean {
	if (run.font?.kind !== 'embedded' || run.own || run.underline || run.strike || run.link)
		return false;
	const [a, b, c, d, e, f] = page.currentTransform();
	const scale = Math.hypot(a, b);
	const determinant = a * d - b * c;
	if (determinant >= 0 || Math.abs(scale - Math.hypot(c, d)) > 0.00001) return false;
	const quarterTurn = Math.PI / 2;
	const radians = (rotation / 90) * quarterTurn;
	const matchesShape =
		Math.abs(a / scale - Math.cos(radians)) < 0.00001 &&
		Math.abs(b / scale + Math.sin(radians)) < 0.00001;
	const orientation10 = (Math.atan2(Math.sin(radians), Math.cos(radians)) / quarterTurn) * 900;
	const normalAngle = orientation10 < 0 ? Math.round(orientation10 * 1e9) / 1e9 : orientation10;
	const orientation = (Math.trunc(normalAngle) / 900) * quarterTurn;
	const cos = matchesShape ? Math.cos(orientation) : a / scale;
	const sin = matchesShape ? -Math.sin(orientation) : b / scale;
	const unit = grid * scale;
	const snap = (value: number) => Math.round(value / unit) * unit;
	const left = snap(a * x + c * y + e);
	const top = snap(b * x + d * y + f);
	const face = run.font.font;
	const em = run.size * scale;
	let width = 0;
	page.save();
	page.concat([
		d / determinant,
		-b / determinant,
		-c / determinant,
		a / determinant,
		(c * f - d * e) / determinant,
		(b * e - a * f) / determinant,
	]);
	page.fillColor(run.color.r, run.color.g, run.color.b);
	if (run.alpha < 1) page.alpha(run.alpha);
	for (const [index, character] of [...run.text].entries()) {
		const distance = Math.floor(width * deviceFontSize) * unit;
		page.save();
		page.concat([cos, sin, sin, -cos, left + snap(distance * cos), top + snap(distance * sin)]);
		page.embeddedText(face, em, 0, 0, character);
		page.restore();
		width +=
			face.width(character) + (run.kerning?.[index] ?? 0) / 1000 + run.letterSpacing / run.size;
	}
	page.restore();
	return true;
}

/** Returns where the row ends. `placed`: the part of its only span to draw. */
function drawRow(
	page: PdfVectorPage,
	row: Element,
	spans: Element[],
	alpha: number,
	fonts: PdfFontSet | undefined,
	familyOf: SvgFontFamilyMapper,
	origin?: { x: number; y: number },
	layer?: SvgTextLayer,
	letters?: SvgRunPainter,
	placed?: PlacedLetters,
): number {
	const own = row.hasAttribute('data-letters');
	let shift = 0;
	const pairPlacement = row.getAttribute('data-pdf-pair-placement') === 'true';
	let total = 0;
	let chars = 0;
	let spaces = 0;
	const runs: Run[] = [];
	for (const span of spans) {
		const raw = placed?.text ?? span.textContent ?? '';
		shift += number(span.getAttribute('dy'));
		if (!raw) continue;
		const value = resolveCurrentColor(span, inherited(span, 'fill') ?? '#000000');
		// The colour of a gradient is that of `letters`.
		const color = own && urlId(value) ? { r: 0, g: 0, b: 0, a: 1 } : parseColor(value);
		if (!color) continue;
		const size = number(inherited(span, 'font-size'), 12);
		const { family, bold, italic } = fontStyle(span, familyOf);
		const symbols = symbolFont(span);
		const shaped = shapedSpans.get(span);
		const font = symbols ?? shaped?.font ?? resolvePdfTextFont(raw, family, bold, italic, fonts);
		if (!font && !layer) throw new PdfFallback('text outside the WinAnsi character set');
		const letterSpacing = number(span.getAttribute('letter-spacing'));
		const decoration = inherited(span, 'text-decoration') ?? '';
		const encoded = font?.kind === 'standard' ? font.encoded : raw;
		const characters = [...encoded];
		const count = shaped?.count ?? characters.length;
		const face = font?.kind === 'embedded' ? font.font : undefined;
		const pairAdjustments =
			face && !shaped && inherited(span, 'font-kerning') === 'normal'
				? characters.slice(1).map((right, i) => face.kern(characters[i]!, right) * 1000)
				: undefined;
		// Device advances carry the line layout. Legacy kerning still offsets the second glyph.
		const glyphPlacements =
			pairPlacement && face?.font.tables.has('kern') && !face.font.tables.has('GPOS')
				? pairAdjustments?.map((value) => value / 2)
				: undefined;
		const kerning = glyphPlacements ? undefined : pairAdjustments;
		const measure = (text: string) =>
			font?.kind === 'standard'
				? pdfTextWidth(text, font.baseFont)
				: (face ?? layer!.font).width(text);
		const glyphWidth =
			(shaped?.width ?? measure(encoded)) * size +
			((kerning?.reduce((sum, value) => sum + value, 0) ?? 0) * size) / 1000;
		const requestedWidth =
			span.getAttribute('lengthAdjust') === 'spacingAndGlyphs'
				? number(span.getAttribute('textLength'), 0)
				: 0;
		const requestedScale = symbols
			? number(span.getAttribute('data-pdf-symbol-scale'), 1)
			: requestedWidth / glyphWidth;
		const glyphScale = requestedScale >= 0.01 && requestedScale <= 100 ? requestedScale : 1;
		const places = placed?.places;
		const width = places
			? places.at(-1)! + measure(characters.at(-1)!) * size
			: glyphWidth * glyphScale + letterSpacing * count;
		total += width;
		chars += count;
		const blanks = encoded.split(' ').length - 1;
		spaces += blanks;
		runs.push({
			text: encoded,
			source: raw,
			font,
			size,
			color,
			alpha: alpha * color.a * number(inherited(span, 'fill-opacity'), 1),
			shift,
			underline: decoration.includes('underline'),
			strike: decoration.includes('line-through'),
			letterSpacing,
			...(kerning && { kerning }),
			...(glyphPlacements && { glyphPlacements }),
			own: shaped?.spacing,
			count,
			spaces: blanks,
			width,
			glyphScale,
			link: span.getAttribute('data-pdf-text-link'),
			...(symbols && {
				own: {
					replacementText: [...raw].map((text, index) => ({ index, text })),
					...(italic && { skew: OBLIQUE }),
				},
			}),
		});
	}
	if (!runs.length) return origin?.x ?? 0;
	const deviceFontSize = number(row.getAttribute('data-pdf-device-font-size'));
	const layoutFontSize = number(row.getAttribute('data-pdf-layout-font-size'), deviceFontSize);
	const deviceScale = number(row.getAttribute('data-pdf-width-scale'), 1);
	const rotationGrid = number(row.getAttribute('data-pdf-rotation-grid'));
	const rotation = number(row.getAttribute('data-pdf-rotation-angle'));
	const wordSpacing = number(row.getAttribute('word-spacing'));
	const length =
		spans.length === 1 &&
		spans[0] === row &&
		row.getAttribute('lengthAdjust') === 'spacingAndGlyphs'
			? 0
			: number(row.getAttribute('textLength'), 0);
	const single = runs.length === 1 ? runs[0] : undefined;
	const ratio = length / total;
	const proportional =
		ratio >= 0.01 &&
		ratio <= 100 &&
		single?.font?.kind === 'embedded' &&
		!single.kerning &&
		!single.letterSpacing &&
		!wordSpacing &&
		row.getAttribute('data-pdf-proportional-advances') === 'true';
	const distribute = length > 0 && chars > 0 ? (length - total) / chars : 0;
	total += wordSpacing * spaces + distribute * chars;
	const anchor = inherited(row, 'text-anchor');
	let x = origin?.x ?? number(row.getAttribute('x'), 0);
	const y =
		(origin?.y ?? number(row.getAttribute('y'), 0)) +
		baselineShift(inherited(row, 'dominant-baseline')) * runs[0]!.size;
	const drawTransform =
		row.getAttribute('data-pdf-round-origin') === 'true' ? page.currentTransform() : undefined;
	const millipoint = (value: number, scale: number, offset: number) =>
		(Math.round((value * scale + offset) * 1000) / 1000 - offset) / scale;
	if (anchor === 'middle') x -= total / 2;
	else if (anchor === 'end') x -= total;
	for (const run of runs) {
		const baseline = y + run.shift;
		const advance = run.width + wordSpacing * run.spaces + distribute * run.count;
		if (layer) {
			layer.paint(page, { source: run.source, size: run.size, x, baseline, advance });
			x += advance;
			continue;
		}
		const { font } = run;
		if (!font) continue;
		if (
			rotationGrid > 0 &&
			deviceFontSize > 0 &&
			paintRotatedGlyphs(page, run, x, baseline, rotationGrid, deviceFontSize, rotation)
		) {
			x += advance;
			continue;
		}
		const adjustments =
			deviceFontSize > 0 && font.kind === 'embedded' && !run.own
				? deviceGlyphAdjustments(
						font.font,
						run.text,
						deviceFontSize,
						'truncateFontAdvances',
						undefined,
						run.kerning,
						layoutFontSize,
						run.glyphPlacements,
					)
				: undefined;
		page.save();
		const [paintX, paintY] =
			drawTransform &&
			drawTransform[0] &&
			drawTransform[3] &&
			drawTransform[1] === 0 &&
			drawTransform[2] === 0
				? [
						millipoint(x, drawTransform[0], drawTransform[4]),
						millipoint(baseline, drawTransform[3], drawTransform[5]),
					]
				: [x, baseline];
		const painted: PdfPaintedText = {
			...run,
			font,
			size: proportional ? run.size * ratio : run.size,
			x: paintX,
			baseline: paintY,
			width: advance,
			decorationThickness: run.size * 0.06,
			spacing: {
				word: wordSpacing / run.glyphScale,
				character:
					proportional || !run.count
						? 0
						: (run.letterSpacing + (adjustments ? 0 : distribute)) / run.glyphScale,
				...(proportional && { drawSize: run.size }),
				...(run.glyphScale * deviceScale !== 1 && { scale: run.glyphScale * deviceScale * 100 }),
				...(run.kerning && { kerning: run.kerning }),
				...(adjustments && { adjustments }),
				...run.own,
				...(placed?.places && { places: placed.places }),
			},
		};
		if (own && letters) letters(page, row, painted);
		else paintPdfText(page, painted);
		page.restore();
		if (run.link && run.alpha > 0 && advance > 0) {
			const [ascent, descent, left] = linkInkBounds(run);
			page.recordTextLink({
				url: run.link,
				rect: [
					x + Math.min(left * run.glyphScale, advance / 2),
					baseline - ascent,
					x + advance,
					baseline + descent,
				],
			});
		}
		x += advance;
	}
	return x;
}
