/**
 * The letters of an SVG `<text>` marked `data-letters` (WordArt of a worksheet): filled with a
 * gradient through their own clip, hollow, or with an outline over them. Other text is painted in
 * one colour (`paintPdfText`).
 */
import { paintPdfText, type PdfPaintedText } from './pdf-drawing';
import { resolvePdfTextFont, type PdfTextFont } from './pdf-drawing-font';
import type { PdfFontSet } from './pdf-embedded-font';
import { pdfTextWidth } from './pdf-fonts';
import { parsePath } from './pdf-path';
import { pathSampler } from './pdf-path-sampler';
import { childElements } from './pdf-svg-dom';
import { gradientPaint, isGradient, pathBounds } from './pdf-svg-gradient';
import { inherited, number, parseColor, PdfFallback, urlId } from './pdf-svg-style';
import { directedText, shapedSpanOf, type SvgFontFamilyMapper } from './pdf-svg-text';
import type { PdfVectorPage } from './pdf-vector';

/** A letter placed on a path: a character, or a glyph that a shaped run gave it. */
interface PathLetter {
	font: PdfTextFont;
	text: string;
	width: number;
	glyphs?: readonly { glyph: number; text: string }[];
}

export interface GradientFrame {
	/** The box the gradient spans. */
	box: readonly [number, number, number, number];
	/** From the space of the box to that of the letter. */
	matrix: readonly [number, number, number, number, number, number];
}

export function paintSvgLetters(
	page: PdfVectorPage,
	text: Element,
	run: PdfPaintedText,
	byId: (id: string | undefined) => Element | undefined,
	frame?: GradientFrame,
): void {
	const { alpha, x, baseline, size, width, spacing } = run;
	const stroke = parseColor(inherited(text, 'stroke'));
	const target = byId(urlId(inherited(text, 'fill')));
	// The line of the run, as the box of its `<text>` is in a browser.
	const gradient =
		isGradient(target) &&
		gradientPaint(
			target,
			frame ? [...frame.box] : [x, baseline - size * 0.93, width, size * 1.17],
			byId,
		);
	let written = false;
	if (gradient) {
		page.save();
		paintPdfText(page, { ...run, alpha: 1, spacing: { ...spacing, clipped: true } });
		const opacity = alpha * gradient.opacity;
		if (opacity < 1) page.alpha(opacity);
		page.paintShading(
			gradient.shading,
			frame ? [frame.matrix, ...gradient.matrices] : gradient.matrices,
		);
		page.restore();
		written = true;
	} else if (alpha > 0) {
		paintPdfText(page, run);
		written = true;
	}
	if (!stroke) {
		// Hollow letters without an outline still select and copy.
		if (!written) paintPdfText(page, { ...run, spacing: { ...spacing, invisible: true } });
		return;
	}
	page.save();
	page.strokeColor(stroke.r, stroke.g, stroke.b);
	const dashes = (inherited(text, 'stroke-dasharray') ?? '').split(/[\s,]+/).map(Number);
	page.lineStyle(
		number(inherited(text, 'stroke-width'), 1),
		0,
		1,
		dashes.every((dash) => dash > 0) ? dashes : [],
	);
	// The outline is the same letters again: they are read once.
	if (written) page.beginActualText('');
	paintPdfText(page, { ...run, alpha: stroke.a, spacing: { ...spacing, outlined: true } });
	if (written) page.endMarked();
	page.restore();
}

/**
 * A line of text set along a path (`<textPath startOffset="50%">` centred on it), letter by letter:
 * each is placed and turned as the path runs under its middle. False when there is no such path.
 */
export function drawSvgTextOnPath(
	page: PdfVectorPage,
	text: Element,
	alpha: number,
	fonts: PdfFontSet | undefined,
	familyOf: SvgFontFamilyMapper | undefined,
	byId: (id: string | undefined) => Element | undefined,
	/** Paints one letter; `frame` is where the gradient of the whole line lies. */
	paint: (run: PdfPaintedText, frame: GradientFrame) => void,
): boolean {
	text = directedText(text) ?? text;
	const line = childElements(text).find((child) => child.localName === 'textPath');
	const path = byId(line?.getAttribute('href')?.replace(/^#/, ''));
	const segments = parsePath(path?.getAttribute('d') ?? '');
	const sampler = segments && pathSampler(segments);
	if (!line || !segments || !sampler) return false;
	const attribute = (name: string) => inherited(text, name) ?? '';
	const size = number(attribute('font-size'), 12);
	const weight = attribute('font-weight');
	const bold = weight === 'bold' || number(weight) >= 600;
	const italic = attribute('font-style') === 'italic';
	const written = attribute('font-family');
	const family = familyOf?.(written) ?? written;
	const letterOf = (char: string) => {
		const font = resolvePdfTextFont(char, family, bold, italic, fonts);
		if (!font) throw new PdfFallback('text outside the WinAnsi character set');
		const em =
			font.kind === 'embedded' ? font.font.width(char) : pdfTextWidth(font.encoded, font.baseFont);
		return { font, text: font.kind === 'embedded' ? char : font.encoded, width: em * size };
	};
	// A line put in display order has a span for each part; a shaped one (Arabic, joined) is placed
	// glyph by glyph, each in the form it takes in its word.
	const pieces = childElements(line).filter((child) => child.localName === 'tspan');
	const letters = (pieces.length ? pieces : [line]).flatMap((piece): PathLetter[] => {
		const shaped = shapedSpanOf(piece);
		if (shaped?.font.kind !== 'embedded')
			return [...(piece.textContent ?? '')].map((char) => letterOf(char));
		const face = shaped.font.font;
		return shaped.spacing.glyphs.map((cluster) => ({
			font: shaped.font,
			text: cluster.text,
			width: face.glyphWidth(cluster.glyph) * size,
			glyphs: [cluster],
		}));
	});
	const total = letters.reduce((sum, letter) => sum + letter.width, 0);
	const [left, top, width, height] = pathBounds(segments) ?? [0, 0, 1, 1];
	const box = [left, top - size * 0.93, width, height + size * 1.17] as const;
	const fill = attribute('fill') || '#000000';
	const gradient = !!urlId(fill);
	const color = (gradient ? undefined : parseColor(fill)) ?? { r: 0, g: 0, b: 0, a: 1 };
	const own = alpha * color.a * number(attribute('fill-opacity'), 1);
	let at = sampler.length / 2 - total / 2;
	for (const letter of letters) {
		const { x, y, angle } = sampler.at(at + letter.width / 2);
		at += letter.width;
		const [cos, sin] = [Math.cos(angle), Math.sin(angle)];
		page.save();
		page.concat([cos, sin, -sin, cos, x, y]);
		const { glyphs, ...drawn } = letter;
		paint(
			{
				...drawn,
				size,
				color,
				alpha: own,
				x: -letter.width / 2,
				baseline: 0,
				spacing: glyphs ? { glyphs } : {},
				...{ underline: false, strike: false, decorationThickness: 0 },
			},
			// The space the path is in.
			{ box, matrix: [cos, -sin, sin, cos, -x * cos - y * sin, x * sin - y * cos] },
		);
		page.restore();
	}
	return true;
}
