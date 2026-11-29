/**
 * Small caps (`a:rPr/@cap="small"`) as PowerPoint draws them, as CSS-ready parts for a renderer
 * (DOM-free): a run keeps its own element at its full size, and its text is drawn as nested parts,
 * each lowercase part as its capitals at 0.8 of the run's size (`em`, with `text-transform`), the
 * rest at full size. The splitting rule is `text/small-caps` (`powerPointSmallCapsRuns`).
 *
 * PowerPoint draws a small-caps run's underline and strikethrough once, at the run's full size
 * (its PDF: one 2.88 pt underline under 40 pt Arial "Small Caps", as under "SMALL CAPS" in plain
 * 40 pt, where 32 pt has 2.4 pt). A browser draws an underline declared on the run's element
 * through the nested smaller parts at the run's size, so a part never redeclares it. A
 * line-through is not (Chromium places it from the smaller part's ascent, about 0.18 em too low),
 * so the renderer takes it off the run ({@link withoutLineThrough}) and every part draws its own
 * ({@link lineThroughStyle}): a small part's strike is then at its own size.
 */
import type { TextStyle } from '../../core/types/text';
import { powerPointSmallCapsRuns, powerPointSmallCapsScale } from '../../../text/small-caps';
import { STRIKEOUT_METRICS } from './strikeout-metrics.generated';

/** A CSS style map (keys are camel-cased CSS properties). */
export type PartStyle = Record<string, string | number>;

/** One part of a small-caps run's text. */
export interface SmallCapsPart {
	/** The source text of the part. */
	text: string;
	/** Set on a lowercase part: the scale of its size (0.8, or 1 in a superscript or subscript). */
	scale?: number;
	/** Drawn in capitals with `text-transform` (a letter with no single capital, ß, is not). */
	caps: boolean;
	/** A lowercase part's size relative to the run (`em`) and its `text-transform`. */
	style: PartStyle;
}

/**
 * The parts of a small-caps run's `text`: PowerPoint 16 draws each lowercase letter as its capital
 * at 0.8 of the run's size and everything else at full size, and in a superscript or subscript run
 * (`baseline`) draws the capitals at the script's own size.
 */
export function smallCapsParts(text: string, baseline?: number): SmallCapsPart[] {
	const scale = powerPointSmallCapsScale(baseline);
	return powerPointSmallCapsRuns(text, 0).map((run) => {
		const source = text.slice(run.from, run.to);
		const caps = run.small && run.text !== source;
		if (!run.small) {
			return { text: source, caps, style: {} };
		}
		const style: PartStyle = { fontSize: `${scale}em` };
		if (caps) {
			style.textTransform = 'uppercase';
		}
		return { text: source, scale, caps, style };
	});
}

const STRIKE = /\s*line-through/;

/** The line-through part of a run's decoration, which a nested part draws itself. */
export function lineThroughStyle(style: PartStyle | undefined): PartStyle | undefined {
	const line = String(style?.textDecoration ?? '');
	if (!STRIKE.test(line)) {
		return undefined;
	}
	// `dblStrike` (no underline sharing the declaration) is a double line.
	return style?.textDecorationStyle && !line.includes('underline')
		? { textDecoration: 'line-through', textDecorationStyle: style.textDecorationStyle }
		: { textDecoration: 'line-through' };
}

/** `style` without its line-through (an underline and the rest are kept). */
export function withoutLineThrough<T extends PartStyle>(style: T): T {
	const line = String(style.textDecoration ?? '');
	if (!STRIKE.test(line)) {
		return style;
	}
	const next: PartStyle = { ...style, textDecoration: line.replace(STRIKE, '').trim() };
	if (!next.textDecoration) {
		delete next.textDecoration;
		delete next.textDecorationStyle;
		delete next.textDecorationThickness;
	}
	return next as T;
}

const DECORATION = /^text(Decoration|UnderlineOffset)/;

/** Where a part's spacing is decided: the part, its font family override and the part after it. */
export type PartSpacing = (
	part: SmallCapsPart,
	fontFamily: string | undefined,
	next: SmallCapsPart | undefined,
) => PartStyle;

/**
 * The content of a small-caps run as nested parts in place of its text: each of `pieces` (the
 * run's text, already split by script font or into underlined words) split into
 * {@link smallCapsParts}, keeping the piece's own style (without its decoration unless
 * `keepDecoration`), with `lineThrough` (the run's, see {@link lineThroughStyle}) and the part's
 * own style, then `spacing`'s for the part.
 */
export function nestSmallCapsParts(
	pieces: readonly { text: string; style?: PartStyle }[],
	baseline: number | undefined,
	lineThrough: PartStyle | undefined,
	spacing: PartSpacing,
	keepDecoration = false,
): { text: string; style: PartStyle }[] {
	const parts = pieces.flatMap((piece) => {
		const own: PartStyle = {};
		for (const [key, value] of Object.entries(piece.style ?? {})) {
			if (keepDecoration || !DECORATION.test(key)) {
				own[key] = value;
			}
		}
		return smallCapsParts(piece.text, baseline).map((part) => ({ part, own }));
	});
	return parts.map(({ part, own }, index) => ({
		text: part.text,
		style: {
			...own,
			...lineThrough,
			...part.style,
			...spacing(
				part,
				typeof own.fontFamily === 'string' ? own.fontFamily : undefined,
				parts[index + 1]?.part,
			),
		},
	}));
}

/** The font a part paints with (a renderer's run font spec; px sizes). */
export interface PartFont {
	fontFamily?: string | undefined;
	fontSizePx?: number | undefined;
	bold?: boolean | undefined;
	italic?: boolean | undefined;
	/** Drawn in capitals: measured as the capitals it paints. */
	caps?: boolean | undefined;
}

/** A renderer's measurements: metric tracking for shape text (none in table cells) and more. */
export interface PartTracker {
	/** The letter-spacing (px) that draws `text` at PowerPoint's width in `font`. */
	tracking(text: string, font: PartFont): number;
	/** Style a run measured against a stand-in face carries until its webfont loads. */
	pending(font: PartFont, authoredPx: number): PartStyle | undefined;
	/** The kerning (px, negative to tighten) of the pair `left` + `right` drawn in `font`. */
	kerning?(left: string, right: string, font: PartFont): number;
	/** The ascent (px) of the box `font` draws its text in, from the baseline to its top. */
	ascent?(font: PartFont): number;
}

/** One part with the font it paints with and its full style inside the run. */
export interface SmallCapsTextPiece {
	text: string;
	/** Set on a lowercase part: the scale of its size. */
	smallCapsScale?: number;
	font: PartFont;
	style: PartStyle;
}

/** The font `part` paints with in a run drawn in `font`. */
export const partFont = (part: SmallCapsPart, font: PartFont): PartFont =>
	part.scale === undefined
		? font
		: { ...font, fontSizePx: font.fontSizePx && font.fontSizePx * part.scale, caps: part.caps };

/** The character a part ends or starts with, as it is drawn. */
const drawnChar = (part: SmallCapsPart, last: boolean): string => {
	const chars = [...part.text];
	const char = (last ? chars[chars.length - 1] : chars[0]) ?? '';
	return part.caps ? char.toUpperCase() : char;
};

/**
 * A part's spacing: the authored `a:rPr/@spc` (PowerPoint scales it with a small part: COM
 * `BoundWidth` of 20 pt Arial small caps with `spc="500"` adds 4 pt after a lowercase letter and
 * 5 pt after a capital or a space), the renderer's metric tracking when it has one, and, when the
 * run is kerned, the kerning of the pair the part ends with and the next part starts with, which a
 * browser does not apply across two elements. PowerPoint kerns that pair at the size of its first
 * letter (COM `BoundWidth`, 40 pt Arial with `kern="1200"`: "To" in small caps narrows the T by
 * 0.72 pt, the T-O pair at 40 pt; "vA" narrows the small V by 2.37 pt, the V-A pair at 32 pt).
 */
function partSpacing(
	part: SmallCapsPart,
	font: PartFont,
	authoredPx: number,
	tracker: PartTracker | undefined,
	next: SmallCapsPart | undefined,
	kern: boolean,
): PartStyle {
	const px = authoredPx * (part.scale ?? 1);
	const spacing = px + (tracker ? tracker.tracking(part.text, font) : 0);
	const kerning =
		kern && next && tracker?.kerning
			? tracker.kerning(drawnChar(part, true), drawnChar(next, false), font)
			: 0;
	return {
		letterSpacing: spacing ? `${spacing}px` : 'normal',
		...(kerning ? { marginRight: `${kerning}px` } : {}),
		...tracker?.pending(font, px),
	};
}

/** The small-caps parts of `text` in `font`, each with its font and full style. */
export function smallCapsTextPieces(
	text: string,
	font: PartFont,
	authoredPx: number,
	baseline: number | undefined,
	tracker?: PartTracker,
	kern = false,
): SmallCapsTextPiece[] {
	const parts = smallCapsParts(text, baseline);
	return parts.map((part, index) => {
		const drawn = partFont(part, font);
		const style = {
			...part.style,
			...partSpacing(part, drawn, authoredPx, tracker, parts[index + 1], kern),
		};
		return part.scale === undefined
			? { text: part.text, font: drawn, style }
			: { text: part.text, smallCapsScale: part.scale, font: drawn, style };
	});
}

/** {@link nestSmallCapsParts} with each part's spacing in `font`. */
export function nestSmallCaps(
	pieces: readonly { text: string; style?: PartStyle }[],
	font: PartFont,
	authoredPx: number,
	baseline: number | undefined,
	lineThrough: PartStyle | undefined,
	tracker?: PartTracker,
	kern = false,
	keepDecoration = false,
): { text: string; style: PartStyle }[] {
	return nestSmallCapsParts(
		pieces,
		baseline,
		lineThrough,
		(part, family, next) =>
			partSpacing(
				part,
				partFont(part, family ? { ...font, fontFamily: family } : font),
				authoredPx,
				tracker,
				next,
				kern,
			),
		keepDecoration,
	);
}

/** PowerPoint's strikethrough of fonts the generated table cannot read (cloud fonts), measured. */
const MEASURED_STRIKEOUT: ReadonlyMap<string, readonly [number, number]> = new Map([
	// PowerPoint 16 PDF of 40 pt Aptos: the line's top 14.33 pt above the baseline, 2.04 pt thick.
	['aptos', [0.3583, 0.051]],
]);

/** The strikethrough metrics of `family` (its first font, as named in the deck), when known. */
export function strikeoutMetrics(
	family: string | undefined,
): readonly [number, number] | undefined {
	const name = family?.split(',')[0]?.replace(/["']/g, '').trim().toLowerCase();
	return name ? (STRIKEOUT_METRICS.get(name) ?? MEASURED_STRIKEOUT.get(name)) : undefined;
}

/**
 * One strikethrough for a whole small-caps run, at the run's full size and position, as PowerPoint
 * draws it: a run with lowercase letters drawn smaller has the same line as one without (its PDF:
 * the top of a 2.04 pt line 10.32 pt above the baseline under 40 pt Arial either way, from the
 * font's `OS/2` strikeout metrics; `dblStrike` draws two such lines, one thickness above and one
 * below). Drawn as a background of the run's element, so it spans its smaller parts, positioned
 * from the top of the element's box, `ascentPx` above the baseline. `undefined` when the font's
 * metrics are not known (the parts then draw their own).
 */
export function strikeLayer(
	font: PartFont,
	ascentPx: number,
	double: boolean,
): PartStyle | undefined {
	const metrics = strikeoutMetrics(font.fontFamily);
	const size = font.fontSizePx;
	if (!metrics || !size || !(ascentPx > 0)) {
		return undefined;
	}
	const [position, thickness] = metrics;
	const tops = double ? [position + thickness, position - thickness] : [position];
	return {
		backgroundImage: tops.map(() => 'linear-gradient(currentColor, currentColor)').join(', '),
		backgroundRepeat: 'no-repeat',
		backgroundSize: tops.map(() => `100% ${thickness * size}px`).join(', '),
		backgroundPosition: tops.map((top) => `0 ${ascentPx - top * size}px`).join(', '),
	};
}

/** The authored `a:rPr/@spc` in CSS px. */
const authoredPx = (style: TextStyle | undefined): number =>
	((style?.characterSpacing ?? 0) * 4) / 300;

/**
 * Draw a run (a piece of a segment: one word or gap, a ruby base) in small caps by nesting its
 * content ({@link nestSmallCaps}); a no-op (returning `false`) unless the segment is small caps. A
 * `u="words"` ruby run nests its word pieces, which keep their underline. The run's strikethrough
 * is one line at its full size ({@link strikeLayer}) when the font's metrics are known, else each
 * part draws its own.
 */
export function nestRunSmallCaps(
	run: {
		text: string;
		style: PartStyle;
		scriptRuns?: { text: string; style?: PartStyle }[];
		underlineWordPieces?: { text: string; style?: PartStyle }[];
	},
	font: PartFont,
	segmentStyle: TextStyle | undefined,
	tracker?: PartTracker,
): boolean {
	if (segmentStyle?.textCaps !== 'small') {
		return false;
	}
	const { fontVariantCaps: _caps, ...base } = run.style;
	const strike = lineThroughStyle(base);
	const layer =
		strike && !base.background && !base.backgroundImage && tracker?.ascent
			? strikeLayer(font, tracker.ascent(font), strike.textDecorationStyle === 'double')
			: undefined;
	const words = run.underlineWordPieces;
	const parts = nestSmallCaps(
		words ?? run.scriptRuns ?? [{ text: run.text }],
		font,
		authoredPx(segmentStyle),
		segmentStyle.baseline,
		layer ? undefined : strike,
		tracker,
		base.fontKerning === 'normal',
		words !== undefined,
	);
	if (words) {
		run.underlineWordPieces = parts;
	} else {
		run.scriptRuns = parts;
	}
	run.style = { ...withoutLineThrough(base), ...layer };
	return true;
}

/**
 * The width `text` paints at in small caps: each part at its size, measured as drawn by
 * `measure` (the run font's width of a string) and corrected by `tracked` (a renderer's metric
 * tracking).
 */
export function smallCapsTextWidth(
	text: string,
	font: PartFont,
	baseline: number | undefined,
	measure: (text: string) => number,
	tracked: (text: string, font: PartFont, width: number) => number,
): number {
	return smallCapsTextPieces(text, font, 0, baseline).reduce((width, part) => {
		const drawn = part.font.caps ? part.text.toUpperCase() : part.text;
		return width + tracked(part.text, part.font, measure(drawn) * (part.smallCapsScale ?? 1));
	}, 0);
}

/**
 * A table cell run's small caps parts (`a:rPr/@cap="small"`): cells draw the authored character
 * spacing (`spc`, hundredths of a point) and no metric tracking, so the parts need no font.
 */
export const cellSmallCapsParts = (
	text: string,
	baseline: number | undefined,
	characterSpacing: number | undefined,
	strike: boolean,
): { text: string; style: PartStyle }[] =>
	nestSmallCaps(
		[{ text }],
		{},
		authoredPx({ characterSpacing }),
		baseline,
		strike ? { textDecoration: 'line-through' } : undefined,
	);
