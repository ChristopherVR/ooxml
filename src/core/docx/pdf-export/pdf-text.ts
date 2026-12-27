/**
 * Writes the text fragments of a laid-out line as real PDF text: a host-supplied font embedded
 * as a subset when one matches, else a standard PDF font. Each fragment is scaled (`Tz`) to the
 * width the layout measured, so line breaks and positions match Print Layout whichever font
 * writes it. DOM-free.
 */
import {
	contentControlTagMetrics,
	contentControlTagStyle,
	contentControlTagTitleOffset,
	fontMetrics,
	kerningMode,
	ptToPx,
	runFontSizePt,
	type LayoutFontSpec,
	type LayoutFragment,
	type LayoutLine,
	type TextMeasurer,
} from '../layout/index';
import type { PdfEmbeddedFont, PdfFontSet } from '../../pdf/write/pdf-embedded-font';
import type { CompatibilityGeneration } from '../compatibility';
import {
	PDF_SYMBOL_FONT,
	encodeWinAnsi,
	pdfBaseFont,
	pdfTextWidth,
} from '../../pdf/write/pdf-fonts';
import { isSymbolEncodedFont, visualBidiText } from '../../text/index';
import type { FontGlyphCluster } from '../../text/truetype/glyph-substitution';

/** The symbol-font conversions the text writer uses, loaded with the PDF export's glyph tables. */
export type DocxPdfSymbolTables = Pick<
	typeof import('../../text/symbol-fonts'),
	'symbolFontBytes' | 'symbolTextToUnicode' | 'symbolMissingGlyph'
>;
import { cssRgba, wordPdfColorChannel } from './pdf-css-color';
import type { PdfTextSpacing, PdfVectorPage } from '../../pdf/write/pdf-vector';
import { paintContentControlTag } from './pdf-content-control-tag';
import { paintEmphasis } from './pdf-emphasis';
import type { DocxPdfReportBuilder } from './pdf-report';
import { smallCapsRuns } from '../caps-display';
import { wordPdfPx } from './pdf-units';
import { effectiveTextScalePercent } from '../simple-types';
import type { WordFragmentPlacement } from './pdf-word-advances';
import type { SmallCapsPdfLine } from './pdf-word-small-caps';
import type { RunEffects } from './pdf-run-effects';
import { paintFlatTextScene } from './pdf-text-scenes';
import {
	hasLegacyEffects,
	LEGACY_OUTLINE_WIDTH_PX,
	legacyEffectLayers,
} from './pdf-legacy-effects';
import { shapeWordGlyphs } from './word-glyphs';

export { cssRgba };

const DEFAULT_FAMILY = 'Calibri';
/** The slope Word shears a face with when the font family has no italic (measured from its PDF). */
const SYNTHETIC_ITALIC_SKEW = 1 / 3;
/**
 * The pen width, in em of the drawn size, that emboldens a face the family has no bold of (render
 * mode 2 with the text colour as the pen). Measured on Word 16's PDFs of Sylfaen and Ink Free at
 * 8, 11, 16, 24 and 48 pt in two colours: the width is always the drawn size / 35 (0.22971,
 * 0.31543, 0.456, 0.68571 and 1.3714 pt), and the glyphs keep the regular face's advances.
 */
const SYNTHETIC_BOLD_EM = 1 / 35;
/** Private-use characters: no font a document names covers them unless it is a symbol font. */
const PRIVATE_USE = /[-]/gu;

/** Sets the fill colour from a CSS colour; returns false for a transparent one. */
export function fillWith(
	page: PdfVectorPage,
	color: string | undefined,
	fallback = '#000000',
): boolean {
	const rgba = color === undefined ? cssRgba(fallback) : (cssRgba(color) ?? cssRgba(fallback));
	if (!rgba || rgba.a === 0) return false;
	page.fillColor(
		wordPdfColorChannel(rgba.r),
		wordPdfColorChannel(rgba.g),
		wordPdfColorChannel(rgba.b),
	);
	return true;
}

/** Pair kerning after each glyph of `text` in 1/1000 em (the last has none). */
function pairAdjustments(
	font: PdfEmbeddedFont,
	text: string,
	shaped?: readonly FontGlyphCluster[],
): number[] {
	if (shaped)
		return shaped.slice(1).map(({ glyph }, i) => font.kernGlyphs(shaped[i]!.glyph, glyph) * 1000);
	const chars = [...text];
	return chars.map((char, index) => {
		const next = chars[index + 1];
		return next === undefined ? 0 : font.kern(char, next) * 1000;
	});
}

/** The fragment as its underline is drawn: in `w:u/@w:color` when it has one, else the text colour. */
function underlined(fragment: LayoutFragment): LayoutFragment {
	return fragment.underlineColor ? { ...fragment, color: fragment.underlineColor } : fragment;
}

export class DocxPdfText {
	/** Colour glyph drawing, set when a supplied font has `COLR` and `CPAL` tables. */
	colour: typeof import('./pdf-colour-glyphs') | undefined;
	/** Off while a watermark is drawn: Word draws those as outlines of the face, never emboldened. */
	emboldenMissingBold = true;
	/** Archival and accessible PDFs keep the underlying text for reading and selection. */
	rasterizeTextScenes = true;
	/** Tab leader placement and Word's baseline grid (`pdf-text-extras`), loaded with the export. */
	leaders: typeof import('./pdf-text-extras') | undefined;
	/** The height of the page being drawn, whose rows Word's baselines are counted on. */
	pageHeightPx = 0;
	/** The page x of the space text is drawn in (a text box's), where the leader grid is anchored. */
	origin: Parameters<typeof import('../layout/leader-origin').leaderOriginPx> | undefined;
	/** The origin for text in a flat, unrotated shape, in the same grid as the page body. */
	pageTextOrigin: { x: number; y: number } | undefined;
	/** The x of the paragraph being drawn, in the space text is drawn in. */
	paragraphXPx = 0;
	#line: LayoutLine | undefined;
	#lineHasLeader = false;
	/** Off for text whose look its text box paints. */
	plain = false;
	effects: RunEffects | undefined;
	/** How the letters of a text effect's layer are written. */
	#mode: PdfTextSpacing | undefined;
	#smallCapsLine: SmallCapsPdfLine | undefined;
	constructor(
		readonly fonts: PdfFontSet,
		readonly measurer: TextMeasurer,
		readonly report: DocxPdfReportBuilder,
		readonly compatibility: CompatibilityGeneration,
		readonly symbols?: DocxPdfSymbolTables,
		/** The missing-glyph box drawing, loaded with the symbol tables. */
		readonly boxes?: typeof import('./pdf-missing-glyph-boxes'),
	) {}

	/** The font a fragment is drawn in, at its drawn size (scripts are smaller). */
	#font(fragment: LayoutFragment): LayoutFontSpec {
		const kerning = kerningMode(fragment.kerningThresholdPt, fragment.fontSizePt);
		const sizePt = runFontSizePt(fragment.fontSizePt, !!fragment.script);
		return {
			family: fragment.fontFamily ?? DEFAULT_FAMILY,
			...(fragment.authoredFontFamily ? { authoredFamily: fragment.authoredFontFamily } : {}),
			sizePx: (sizePt * 96) / 72,
			...(fragment.fontFallback ? { fallback: fragment.fontFallback } : {}),
			...(fragment.bold ? { bold: true } : {}),
			...(fragment.italic ? { italic: true } : {}),
			...(kerning ? { kerning } : {}),
			...(fragment.numSpacing !== undefined ? { numSpacing: fragment.numSpacing } : {}),
			...(fragment.numForm !== undefined ? { numForm: fragment.numForm } : {}),
		};
	}

	/** The visual x offset of a source boundary inside a laid-out fragment. */
	caretOffset(fragment: LayoutFragment, offset: number, length: number): number {
		const index = Math.min(length, Math.max(0, offset));
		let fraction = index / length;
		if (index > 0 && index < length && fragment.text.length === length) {
			const font = this.#font(fragment);
			const width = this.measurer.widthOf(fragment.text, font);
			if (width > 0) fraction = this.measurer.widthOf(fragment.text.slice(0, index), font) / width;
		}
		return fragment.widthPx * (fragment.bidiDirection === 'rtl' ? 1 - fraction : fraction);
	}

	/**
	 * The baseline of `fragment` on a line whose top is at `lineTop`: the fragment box the layout
	 * placed (top and line height, as Print Layout draws a span), else the line's baseline.
	 */
	baseline(fragment: LayoutFragment, line: LayoutLine, lineTop: number): number {
		if (fragment.contentControlTag && line.baselinePx !== undefined)
			return lineTop + line.baselinePx - ptToPx(contentControlTagMetrics.labelRisePt);
		if (fragment.topPx !== undefined && fragment.boxHeightPx !== undefined) {
			const { ascent, descent } = fontMetrics(this.measurer, this.#font(fragment));
			return lineTop + fragment.topPx + (fragment.boxHeightPx - ascent - descent) / 2 + ascent;
		}
		return lineTop + (line.baselinePx ?? line.heightPx * 0.8);
	}

	/**
	 * Draws one text fragment (or tab leader) with its highlight and lines. `gapPx` is the room the
	 * layout left before the next word: it is written as a real space stretched to fill it, so the
	 * PDF's text copies and extracts with its spaces while every word keeps its position.
	 */
	draw(
		page: PdfVectorPage,
		fragment: LayoutFragment,
		x: number,
		line: LayoutLine,
		lineTop: number,
		gapPx = 0,
		markOrLeader?: 'empty' | 'end' | boolean,
	): void {
		const mark = typeof markOrLeader === 'string' ? markOrLeader : undefined;
		const leaderFollowedByText = markOrLeader === true;
		const font = this.#font(fragment);
		if (this.#line !== line) {
			page.beginTextLine();
			this.#line = line;
			this.#lineHasLeader = line.fragments.some(({ leader }) => Boolean(leader));
			this.#smallCapsLine = this.leaders?.planWordSmallCapsLine(
				line,
				fragment,
				font,
				x - fragment.xPx + (this.pageTextOrigin?.x ?? 0),
				(page.width * 4) / 3,
				this.fonts,
			);
		}
		// A line run on past the margin after a tab: Word draws only the characters that start before
		// the page's right edge (measured in compatibility mode 14).
		if (line.pastMargin && !fragment.leader) {
			const edge = (page.width * 4) / 3;
			if (x >= edge) return;
			if (x + fragment.widthPx > edge) {
				const chars = [...fragment.text];
				let kept = 0;
				while (
					kept < chars.length &&
					x + this.measurer.widthOf(chars.slice(0, kept).join(''), font) < edge
				)
					kept++;
				const text = chars.slice(0, kept).join('');
				fragment = { ...fragment, text, widthPx: this.measurer.widthOf(text, font) };
				gapPx = 0;
			}
		}
		// Word puts baselines on whole 1/600 inch steps of the space the text is drawn in.
		const origin = this.#lineHasLeader ? undefined : this.pageTextOrigin;
		const ox = origin?.x ?? 0;
		const oy = origin?.y ?? 0;
		const baseline = this.#wordBaseline(fragment, line, lineTop + oy) - oy;
		x += ox;
		x = (this.leaders?.wordPdfLineXPx(line, fragment, x, (page.width * 4) / 3) ?? x) - ox;
		if (mark === 'end') {
			// A structural space is separate from its neighboring text and draws no ink.
			const size = wordPdfPx(font.sizePx);
			const advance = line.endMark?.rtlMarkAdvancePx;
			// Word leaves a device column in addition to the RTL formatting mark's advance.
			if (advance !== undefined) x -= wordPdfPx(advance) + 96 / 600;
			fillWith(page, fragment.color);
			if (this.fonts.size || this.fonts.embedAll) {
				const face =
					this.fonts.pick(font.family, !!font.bold, !!font.italic, ' ') ?? this.fonts.textLayer;
				const scale = (fragment.widthPx * 100) / (face.width(' ') * size);
				page.embeddedText(face, size, x, baseline, ' ', { scale });
			} else {
				const base = pdfBaseFont(font.family, !!font.bold, !!font.italic);
				const scale = (fragment.widthPx * 100) / (pdfTextWidth(' ', base) * size);
				page.text(base, size, x, baseline, ' ', { scale });
			}
			return;
		}
		const top = fragment.topPx !== undefined ? lineTop + fragment.topPx : lineTop;
		if (fragment.contentControlTag) paintContentControlTag(page, fragment, x, top);
		else if (fragment.background && fragment.widthPx > 0) {
			const height = fragment.boxHeightPx ?? line.heightPx;
			if (fillWith(page, fragment.background, 'transparent')) {
				page.rect(x, top, fragment.widthPx, height);
				page.op('f');
			}
		}
		// A leader's characters keep their own advance and end where the leader does, so the dots
		// of successive lines share one grid, as in Word.
		const leader = fragment.leader ? this.leaders?.leaderRun(this, fragment, font, x) : undefined;
		if (leader) {
			if (
				(fragment.leader === 'dot' || fragment.leader === 'underscore') &&
				leader.text &&
				leader.xPx - x > 0.01
			) {
				// Word writes a space at the tab's start, before the first whole dot cell.
				fillWith(page, fragment.color);
				const space = { ...fragment, widthPx: this.measurer.widthOf(' ', font) };
				this.#text(page, ' ', font, x, baseline, space, 0);
			}
			x = leader.xPx;
			fragment = { ...fragment, widthPx: leader.widthPx };
		}
		const rawText = fragment.leader
			? (leader?.text ?? '')
			: fragment.text.replace(/[\t\n\r]/g, ' ');
		const text =
			!fragment.leader && fragment.bidiDirection === 'rtl'
				? visualBidiText(rawText, 'rtl', fragment.bidiOverride)
				: rawText;
		if (fragment.emphasis && !fragment.leader && !mark && fillWith(page, fragment.color))
			paintEmphasis(page, fragment, text, font, this.measurer, x, baseline);
		if (fragment.leader === 'heavy') {
			this.#rule(page, fragment, x, baseline + font.sizePx * 0.1, 2);
		} else if (
			fragment.listTab &&
			fragment.widthPx > 0 &&
			fragment.bidiDirection !== 'rtl' &&
			(this.fonts.has(font.family) || /^(?:arial|helvetica|courier(?: new)?)$/i.test(font.family))
		) {
			// Word writes an Arial space for the list tab, including after Calibri and Verdana labels.
			// Keep the tab's laid-out advance and preserve the label's metrics when writing that space.
			const { fallback: _fallback, ...style } = font;
			const tabFont = { ...style, family: 'Arial' };
			const space = this.measurer.widthOf(' ', tabFont);
			if (fillWith(page, fragment.color))
				this.#text(page, ' ', tabFont, x, baseline, { ...fragment, widthPx: space }, 0);
		} else if (text.trim() || mark || (text === '\u3000' && fragment.widthPx > 0)) {
			const tag = fragment.contentControlTag;
			fillWith(page, tag ? contentControlTagStyle.text : fragment.color);
			if (tag) {
				const offset = ptToPx(contentControlTagTitleOffset(tag, !!fragment.blockContentControlTag));
				const widthPx = this.measurer.widthOf(text, font);
				this.#text(page, text, font, x + offset, baseline, { ...fragment, widthPx }, 0);
			} else if (fragment.smallCaps && !fragment.leader) {
				const caps = this.#smallCapsLine?.get(fragment.xPx);
				if (!caps) this.#smallCaps(page, text, font, x, baseline, fragment, gapPx);
				else {
					for (const part of caps)
						this.#text(
							page,
							part.text,
							{ ...font, sizePx: part.sizePx },
							part.xPx - ox,
							baseline,
							fragment,
							0,
							part,
						);
				}
			} else if (!this.plain && !fragment.leader && this.effects?.paintsRunEffects(fragment)) {
				const { sizePx } = font;
				const box: [number, number, number, number] = [
					...([x, baseline - sizePx * 0.93, fragment.widthPx, sizePx * 1.17] as const),
				];
				this.effects.paintRunEffects(
					page,
					fragment.textEffects!,
					box,
					this.report,
					(target, mode) => {
						this.#mode = mode;
						this.#text(target, text, font, x, baseline, fragment, gapPx);
						this.#mode = undefined;
					},
				);
			} else if (hasLegacyEffects(fragment.textEffects) && !fragment.leader)
				for (const layer of legacyEffectLayers(fragment.textEffects, font.sizePx)) {
					if (layer.outlined) {
						const pen = cssRgba(fragment.color ?? '#000000');
						page.save();
						if (pen)
							page.strokeColor(
								wordPdfColorChannel(pen.r),
								wordPdfColorChannel(pen.g),
								wordPdfColorChannel(pen.b),
							);
						page.lineStyle(LEGACY_OUTLINE_WIDTH_PX, 0, 0);
						this.#mode = layer.fill ? { emboldened: true } : { outlined: true };
					}
					// Offset by the matrix: Word's text placement would put the copy back on its grid.
					page.save();
					page.concat([1, 0, 0, 1, layer.dxPx, layer.dyPx]);
					fillWith(page, layer.fill ?? fragment.color);
					this.#text(page, text, font, x, baseline, fragment, gapPx);
					page.restore();
					if (layer.outlined) {
						this.#mode = undefined;
						page.restore();
					}
				}
			else this.#text(page, text, font, x, baseline, fragment, fragment.leader ? 0 : gapPx);
		}
		if (leader?.text && fragment.leader === 'dot' && leaderFollowedByText) {
			// The space after a dot leader is selectable even if the tab's target overlaps it.
			const space = { ...fragment, widthPx: this.measurer.widthOf(' ', font) };
			this.#text(page, ' ', font, x + leader.widthPx, baseline, space, 0);
		}
		const thickness = Math.max(0.75, font.sizePx * 0.06);
		if (fragment.underline && !fragment.leader) {
			const rule = this.#underline(fragment, font);
			this.#rule(page, underlined(fragment), x, baseline + rule.offset, rule.width);
		}
		const strikeY = baseline - font.sizePx * 0.28;
		// Word 16 draws a double strikethrough as two lines of the single one's thickness, one
		// thickness apart and centred where the single line is.
		if (fragment.doubleStrike)
			for (const side of [-1, 1])
				this.#rule(page, fragment, x, strikeY + side * thickness, thickness);
		else if (fragment.strike) this.#rule(page, fragment, x, strikeY, thickness);
	}

	/** Whether the PDF can preserve the fragment's text, including replacement glyphs with Unicode. */
	canWriteText(fragment: LayoutFragment): boolean {
		if (fragment.bidiDirection !== 'rtl' || encodeWinAnsi(fragment.text) !== undefined) return true;
		const font = this.#font(fragment);
		return Boolean(this.fonts.pick(font.family, !!font.bold, !!font.italic, fragment.text));
	}

	/** Writes authored whitespace or a tab's blank advance as selectable spaces. */
	drawSpace(
		page: PdfVectorPage,
		fragment: LayoutFragment,
		x: number,
		line: LayoutLine,
		lineTop: number,
	): void {
		if (fragment.widthPx <= 0) return;
		this.#line = line;
		const baseline = this.#wordBaseline(fragment, line, lineTop);
		x = this.leaders?.wordPdfLineXPx(line, fragment, x, (page.width * 4) / 3) ?? x;
		let font = this.#font(fragment);
		// Word writes one space at the left of a blank tab and moves to the stop separately.
		// Filling the entire advance would join independent columns when the PDF is read.
		if (fragment.tab) {
			// The space after a list label is Arial's, in the label's size and style, whatever face
			// draws the label (Word's PDFs of the public corpus: Calibri, Symbol, Wingdings and
			// Courier New labels); a right-to-left line keeps the label's face.
			if (fragment.labelTab && !line.rightToLeft && fragment.bidiDirection !== 'rtl') {
				const { fallback: _fallback, authoredFamily: _authored, ...style } = font;
				font = { ...style, family: 'Arial' };
			}
			fragment = { ...fragment, text: ' ', widthPx: this.measurer.widthOf(' ', font) };
		}
		fillWith(page, fragment.color);
		this.#text(page, fragment.text, font, x, baseline, fragment, 0);
	}

	/**
	 * The baseline on Word's grid: Word's line rule (`wordBaselinePx`) for text on a single-spaced
	 * line's baseline, moved by any raise or lowering and written where Word's PDF puts that row
	 * (`wordPdfPageBaselinePx`), else the baseline rounded to a whole row.
	 */
	#wordBaseline(fragment: LayoutFragment, line: LayoutLine, lineTop: number): number {
		const baseline = this.baseline(fragment, line, lineTop);
		return (
			this.leaders?.wordFragmentBaselinePx(
				baseline,
				line,
				lineTop,
				fragment.contentControlTag,
				this.pageHeightPx,
			) ?? wordPdfPx(baseline)
		);
	}

	#underline(fragment: LayoutFragment, font: LayoutFontSpec): { offset: number; width: number } {
		const face = this.fonts.has(font.family)
			? this.fonts.pick(font.family, !!font.bold, !!font.italic, fragment.text)?.font
			: undefined;
		const post = face?.tables.get('post');
		if (!face || !post || post.length < 12)
			return { offset: font.sizePx * 0.12, width: Math.max(0.75, font.sizePx * 0.06) };
		const metrics = new DataView(face.data.buffer, face.data.byteOffset + post.offset, post.length);
		const scale = wordPdfPx(font.sizePx) / face.unitsPerEm;
		const width = wordPdfPx(metrics.getInt16(10) * scale);
		return { offset: wordPdfPx(-metrics.getInt16(8) * scale) + width / 2, width };
	}

	/** Adjacent underlined text with the same stroke shares one continuous rule. */
	paintUnderlines(page: PdfVectorPage, line: LayoutLine, x: number, top: number): void {
		for (let index = 0; index < line.fragments.length; index++) {
			const first = line.fragments[index]!;
			if (!first.underline || first.leader || first.object) continue;
			let last = first;
			const rule = this.#underline(first, this.#font(first));
			const baseline = this.#wordBaseline(first, line, top);
			for (let next = line.fragments[index + 1]; next; next = line.fragments[index + 1]) {
				if (
					!next.underline ||
					next.object ||
					next.leader ||
					next.color !== first.color ||
					next.underlineColor !== first.underlineColor
				)
					break;
				const nextRule = this.#underline(next, this.#font(next));
				if (
					nextRule.width !== rule.width ||
					nextRule.offset + this.#wordBaseline(next, line, top) !== rule.offset + baseline
				)
					break;
				last = next;
				index++;
			}
			const rawStart = x + first.xPx;
			const rawEnd = x + last.xPx + last.widthPx;
			const pageWidthPx = (page.width * 4) / 3;
			const start = this.origin
				? rawStart
				: (this.leaders?.wordPdfPageColumnPx(rawStart, pageWidthPx) ?? rawStart);
			const end = this.origin
				? rawEnd
				: (this.leaders?.wordPdfPageColumnPx(rawEnd, pageWidthPx) ?? rawEnd);
			this.#rule(
				page,
				{ ...underlined(first), widthPx: end - start },
				start,
				baseline + rule.offset,
				rule.width,
			);
		}
	}

	#rule(
		page: PdfVectorPage,
		fragment: LayoutFragment,
		x: number,
		y: number,
		thickness: number,
	): void {
		if (!fragment.widthPx || thickness <= 0 || !fillWith(page, fragment.color)) return;
		page.rect(x, y - thickness / 2, fragment.widthPx, thickness);
		page.op('f');
	}

	#smallCaps(
		page: PdfVectorPage,
		text: string,
		font: LayoutFontSpec,
		x: number,
		y: number,
		fragment: LayoutFragment,
		gapPx: number,
	): void {
		const parts = smallCapsRuns(text, font.sizePx).map(({ text: upper, sizePx }) => {
			const face = { ...font, sizePx };
			return { text: upper, face, width: this.measurer.widthOf(upper, face) };
		});
		const natural = parts.reduce((sum, part) => sum + part.width, 0);
		if (natural <= 0) return;
		for (const [index, part] of parts.entries()) {
			const widthPx = (fragment.widthPx * part.width) / natural;
			this.#text(
				page,
				part.text,
				part.face,
				x,
				y,
				{ ...fragment, widthPx },
				index === parts.length - 1 ? gapPx : 0,
			);
			x += widthPx;
		}
	}

	/**
	 * The run's own font for text with private-use characters it has no glyph for: Word draws such
	 * a character with the font's missing-glyph glyph (glyph 0) and keeps the rest of the word in
	 * the font (#430), where no font covering all of `text` would write it all as `?` in a standard
	 * font. Only the family's own file, or the one that stands in for it (Word's default face for
	 * a missing symbol font, #734), counts; a character of a script falls back to another font.
	 */
	#withNotdef(family: string, bold: boolean, italic: boolean, text: string) {
		const covered = text.replace(PRIVATE_USE, '');
		if (covered.length === text.length || !this.fonts.has(family)) return undefined;
		const font = this.fonts.pick(family, bold, italic, covered);
		return font && this.fonts.writes(family, font) ? font : undefined;
	}

	#text(
		page: PdfVectorPage,
		text: string,
		font: LayoutFontSpec,
		x: number,
		y: number,
		fragment: LayoutFragment,
		gapPx: number,
		wordPlacement?: WordFragmentPlacement,
	): void {
		const { family, sizePx } = font;
		text = text.replace(/[\uFE0E\uFE0F]/g, '');
		if (!text) return;
		// Word draws glyphs at the PDF device size on the advances of the authored one.
		const drawPx = this.leaders?.wordPdfFontSizePx(sizePx, this.pageHeightPx) ?? wordPdfPx(sizePx);
		const bold = !!font.bold;
		const italic = !!font.italic;
		const spacing = fragment.characterSpacingPx ?? 0;
		const length = [...text].length;
		const fit = (natural: number, glyphCount = length) => {
			// The pair kerning with the next fragment's first glyph is part of the width, not of this text.
			const target = fragment.widthPx - (fragment.kernAfterPx ?? 0) - spacing * glyphCount;
			if (!(natural > 0) || !(target > 0)) return 100;
			return Math.min(200, Math.max(50, (target / natural) * 100));
		};
		// A trailing space whose advance (with word spacing, all scaled by Tz) spans the gap.
		const space = gapPx > 0 && !/\s$/.test(text);
		const wordSpacing = (scale: number, spaceNatural: number) =>
			(gapPx * 100) / scale - spaceNatural - spacing;
		// Without the symbol font's file: Symbol's codes are the standard Symbol font's, and other
		// symbol fonts' pictures are written as their Unicode equivalents where they have one. PDF/A
		// takes a supplied font that draws the equivalent over the unembedded Symbol font.
		let symbolBytes: string | undefined;
		if (
			this.symbols &&
			isSymbolEncodedFont(family) &&
			!this.fonts.pick(family, bold, italic, text)
		) {
			const unicode = this.symbols.symbolTextToUnicode(family, text);
			if (!this.fonts.embedAll || !unicode || !this.fonts.pick(family, bold, italic, unicode))
				symbolBytes = this.symbols.symbolFontBytes(family, text);
			text = unicode ?? text;
		}
		const missingOf = this.boxes?.missingGlyphOf(font, this.symbols!, this.fonts, text);
		if (missingOf) {
			this.boxes!.drawWithMissingGlyphs(
				page,
				text,
				font,
				x,
				y,
				fragment,
				gapPx,
				missingOf,
				this.measurer,
				(piece, left, widthPx, gap) =>
					this.#text(page, piece, font, left, y, { ...fragment, widthPx }, gap),
			);
			return;
		}
		const ascii = symbolBytes ?? encodeWinAnsi(text);
		const embedded =
			symbolBytes === undefined && (this.fonts.prefers(family) || ascii === undefined)
				? (this.fonts.pick(family, bold, italic, text) ??
					this.#withNotdef(family, bold, italic, text))
				: undefined;
		if (embedded) {
			// Kerned text is drawn pair by pair at the nominal widths (Word applies no scaling for it).
			const shaped = shapeWordGlyphs(embedded.font, text, fragment);
			const glyphs =
				shaped && space ? [...shaped, { glyph: embedded.glyphOf(32), text: ' ' }] : shaped;
			const kerning =
				font.kerning !== 'normal'
					? undefined
					: shaped
						? shaped.map(({ glyph }, index) => {
								const next = shaped[index + 1];
								return next ? embedded.kernGlyphs(glyph, next.glyph) * 1000 : 0;
							})
						: pairAdjustments(embedded, text);
			const kerned = kerning ? kerning.reduce((sum, value) => sum + value, 0) / 1000 : 0;
			const natural =
				shaped?.reduce((width, cluster) => width + embedded.glyphWidth(cluster.glyph), 0) ??
				embedded.width(text);
			const scale = fit((natural + kerned) * sizePx, shaped?.length);
			// The family has no bold face: thicken the regular one, as Word does.
			const embolden = this.emboldenMissingBold && bold && !embedded.bold;
			const options: PdfTextSpacing = {
				...(embolden && !this.#mode ? { emboldened: true } : {}),
				...this.#mode,
				character: spacing,
				...(kerning?.some(Boolean) ? { kerning } : {}),
				...(glyphs ? { glyphs } : {}),
				scale,
				// The family has no italic face: slant the regular one, as Word does.
				...(italic && !embedded.italic ? { skew: SYNTHETIC_ITALIC_SKEW } : {}),
				...(drawPx !== sizePx ? { drawSize: drawPx } : {}),
				...(space ? { word: wordSpacing(scale, embedded.width(' ') * sizePx) } : {}),
			};
			const shown = space ? `${text} ` : text;
			if (fragment.leader === 'dot' && !this.origin && text[0] === '.' && this.leaders) {
				const leader = this.leaders.dotLeaderPdfPlacement(
					x,
					length,
					fragment.widthPx,
					drawPx,
					page.width / 0.75,
					embedded.pdfWidth?.('.') ?? Math.round(embedded.width('.') * 1000),
					effectiveTextScalePercent(fragment.textScalePercent),
				);
				x = leader.x;
				Object.assign(options, leader.spacing);
			}
			// A small-caps piece brings its own place on Word's grid: the fragment's width is the whole
			// word's, so fitting the piece to it would stretch it.
			if (wordPlacement) {
				options.character = wordPlacement.characterSpacingPx;
				options.scale = 100;
				options.adjustments = wordPlacement.adjustments;
			}
			const placement = wordPlacement
				? undefined
				: this.leaders?.applyWordPlacement(
						this.#line,
						fragment,
						x,
						shown,
						options,
						this.fonts,
						this.paragraphXPx,
						page.width / 0.75,
						this.pageHeightPx,
						this.compatibility,
					);
			x = placement?.xPx ?? x;
			if (fragment.textScene3d && this.rasterizeTextScenes && text.trim()) {
				if (
					paintFlatTextScene(page, fragment.textScene3d, {
						font: embedded,
						size: drawPx,
						x,
						y,
						text,
						spacing: options,
						color: fragment.color,
						stroke: embolden ? drawPx * SYNTHETIC_BOLD_EM : 0,
					})
				)
					return;
				this.report.note('Some 3-D text effects were drawn as ordinary text.');
			}
			if (embedded.family.toLowerCase() === family.toLowerCase())
				this.report.embedded(embedded.family);
			else this.report.substituted(family, embedded.family);
			if (embolden) {
				const pen = cssRgba(fragment.color) ?? cssRgba('#000000');
				page.save();
				if (pen)
					page.strokeColor(
						wordPdfColorChannel(pen.r),
						wordPdfColorChannel(pen.g),
						wordPdfColorChannel(pen.b),
					);
				page.lineStyle(drawPx * SYNTHETIC_BOLD_EM, 0, 0);
			}
			// A colour glyph (COLR/CPAL) is drawn as its coloured layers, never as the base outline.
			if (
				!this.colour?.drawColourText(page, embedded, sizePx, x, y, shown, options, fragment.color)
			) {
				if (placement?.matrixRestarts) {
					const chars = glyphs?.map(({ text }) => text) ?? [...shown];
					const matrices = [
						{ offset: 0, xPx: x, characterSpacingPx: placement.characterSpacingPx },
						...placement.matrixRestarts,
					];
					for (const [index, { offset, xPx, characterSpacingPx }] of matrices.entries()) {
						const end = matrices[index + 1]?.offset ?? chars.length;
						page.embeddedText(embedded, sizePx, xPx, y, chars.slice(offset, end).join(''), {
							...options,
							character: characterSpacingPx,
							adjustments: placement.adjustments.slice(offset, end),
							...(glyphs ? { glyphs: glyphs.slice(offset, end) } : {}),
						});
					}
				} else page.embeddedText(embedded, sizePx, x, y, shown, options);
			}
			if (embolden) page.restore();
			return;
		}
		if (fragment.textScene3d && this.rasterizeTextScenes && text.trim())
			this.report.note('Some 3-D text effects were drawn as ordinary text.');
		let written = ascii;
		const replacementText: { index: number; text: string }[] = [];
		if (written === undefined) {
			written = '';
			for (const character of text) {
				const code = encodeWinAnsi(character);
				if (code === undefined) {
					this.report.missing(character);
					if (fragment.bidiDirection !== 'rtl')
						replacementText.push({ index: written.length, text: character });
				}
				written += code ?? '?';
			}
		}
		const substitute =
			font.fallback?.alternate ??
			(font.fallback?.generic === 'serif'
				? 'Times New Roman'
				: font.fallback?.generic === 'monospace'
					? 'Courier New'
					: family);
		const base =
			symbolBytes === undefined ? pdfBaseFont(substitute, bold, italic) : PDF_SYMBOL_FONT;
		// Reported by family (Helvetica, Times, Courier): the style follows the text.
		this.report.substituted(family, base.replace(/-.*$/, ''));
		// A standard font is fitted to the layout's width with `Tz` anyway, so it is drawn at the
		// rounded size directly (its `Tj` has no per-glyph offsets).
		const scale = fit(pdfTextWidth(written, base) * drawPx);
		page.text(base, drawPx, x, y, space ? `${written} ` : written, {
			...this.#mode,
			character: spacing,
			scale,
			...(replacementText.length ? { replacementText } : {}),
			...(space ? { word: wordSpacing(scale, pdfTextWidth(' ', base) * drawPx) } : {}),
		});
	}
}
