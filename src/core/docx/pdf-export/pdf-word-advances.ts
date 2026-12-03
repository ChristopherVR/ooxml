/**
 * Word 16's per-glyph 1/600 inch advances and PDF `TJ` writer rule (issues #382 and #415).
 * Loaded with the PDF export's text extras (`pdf-text-extras`), not with the eager entry. DOM-free.
 */
import {
	DEFAULT_FONT_SIZE_PT,
	kerningMode,
	type LayoutFragment,
	type LayoutLine,
} from '../layout/index';
import type { PdfEmbeddedFont, PdfFontSet } from '../../pdf/write/pdf-embedded-font';
import type { PdfTextSpacing } from '../../pdf/write/pdf-vector';
import { encodeWinAnsi } from '../../pdf/write/pdf-fonts';
import { isSymbolEncodedFont } from '../../text/index';
import type { FontGlyphCluster } from '../../text/truetype/ligature-substitution';
import { usesStandardLigatures } from '../ligatures';
import { roundWordPdfAdvance, wordPdfPx, wordPdfTextOriginPx } from './pdf-units';
import { advanceWordPdfColumnPx, wordPdfPositionalTextXPx } from './pdf-word-baseline';
import { hasSingleLeadingSpace } from './pdf-leading-space';

/** 1/600 inch device rows per CSS pixel. */
const ROWS_PER_PX = 600 / 96;
const ROW_PX = 96 / 600;
const CHUNK_ROWS = 1024;
/** Constant horizontal slope Word applies to the chunk-local nominal target (fitted on 22" & A4). */
const CHUNK_SLOPE = 1 / 12800;
/** Minimum accumulated pen error, in 1/600 inch rows (0.03 pt = 1/2400"), before Word emits `TJ`. */
const TJ_THRESHOLD_ROWS = 0.25;
/** Device gaps that differ by less than roughly 0.01 pt share one PDF character spacing. */
const TC_TOLERANCE_ROWS = 0.085;
const DEFAULT_FAMILY = 'Calibri';

const row = (value: number) => Math.floor(value + 0.5 + 1e-9);
const cleanText = (text: string) => text.replace(/[\t\n\r]/g, ' ').replaceAll('\uFE0F', '');

/**
 * Word 16's integer 1/600 inch glyph advances for a contiguous run of glyphs (issue #382).
 *
 * Each glyph starts with `baseRows[i]` (its advance at the drawn ppem rounded to whole rows).
 * Glyphs are grouped into maximal chunks whose `nominalRows` sum to at most 1,024 rows:
 * - Inside a chunk (`i < chunkEnd - 1`), Word checks the next glyph's right edge against the
 *   chunk's nominal right edge (`x + base[i] + base[i+1] - floor((nom + nom[i] + nom[i+1]) *
 *   (1 + 1/12800) + 0.5)`): if `>= 2` it takes 1 row off `adv[i]`; if `<= -2` it adds 1 row.
 * - At the end of a complete chunk (`chunkEnd < n`), the last glyph absorbs the remainder so the
 *   chunk reaches the same scaled nominal target, and the next chunk restarts from 0.
 * - The final glyph of a trailing incomplete chunk keeps `baseRows[i]`.
 */
export function wordGlyphAdvances(
	nominalRows: readonly number[],
	baseRows: readonly number[],
): number[] {
	const count = nominalRows.length;
	const advances = baseRows.slice();
	let chunkStart = 0;
	while (chunkStart < count) {
		let chunkNominal = 0;
		let chunkEnd = chunkStart;
		while (chunkEnd < count) {
			const nextNominal = nominalRows[chunkEnd]!;
			if (chunkEnd > chunkStart && chunkNominal + nextNominal > CHUNK_ROWS) break;
			chunkNominal += nextNominal;
			chunkEnd++;
		}
		let x = 0;
		let nom = 0;
		for (let i = chunkStart; i < chunkEnd; i++) {
			const base = baseRows[i]!;
			if (i < chunkEnd - 1) {
				const target = Math.floor(
					(nom + nominalRows[i]! + nominalRows[i + 1]!) * (1 + CHUNK_SLOPE) + 0.5,
				);
				const error = x + base + baseRows[i + 1]! - target;
				advances[i] = error >= 2 ? base - 1 : error <= -2 ? base + 1 : base;
			} else if (chunkEnd < count) {
				advances[i] = Math.round(chunkNominal * (1 + CHUNK_SLOPE)) - x;
			}
			x += advances[i]!;
			nom += nominalRows[i]!;
		}
		chunkStart = chunkEnd;
	}
	return advances;
}

/**
 * Word 16's PDF `TJ` offsets (in whole thousandths of an em) for a run drawn at `drawSizePx`
 * whose target device advances are `advanceRows` (1/600 inch rows) and whose PDF `/W` advances are
 * `widthsEm` (1/1000 em). Word accumulates the drift in rows; once `|acc| >= 0.25` rows (0.03 pt)
 * and the drift exceeds three thousandths of an em, it writes `trunc(accEm + 0.5)` and resets.
 */
export function wordPdfTjOffsets(
	advanceRows: readonly number[],
	widthsEm: readonly number[],
	drawSizePx: number,
	resetAt?: ReadonlySet<number>,
): { offsets: number[]; penDeltaPx: number } {
	const offsets: number[] = [];
	let accRows = 0;
	let penDeltaPx = 0;
	for (let i = 0; i < advanceRows.length; i++) {
		if (resetAt?.has(i)) accRows = 0;
		const widthPx = (widthsEm[i]! / 1000) * drawSizePx;
		accRows += widthPx * ROWS_PER_PX - advanceRows[i]!;
		let tj = 0;
		if (Math.abs(accRows) >= TJ_THRESHOLD_ROWS) {
			const accEm = (accRows / ROWS_PER_PX / drawSizePx) * 1000;
			if (Math.abs(accEm) > 3 + 1e-9) {
				tj = Math.trunc(accEm + 0.5);
				accRows = 0;
			}
		}
		offsets.push(tj);
		penDeltaPx += widthPx - (tj / 1000) * drawSizePx;
	}
	return { offsets, penDeltaPx };
}

/** One spacing value when all the inter-glyph rounding errors are effectively equal. */
export function wordPdfCharacterSpacing(
	advances: readonly number[],
	widthsEm: readonly number[],
	drawSizePx: number,
	start: number,
	count: number,
): number | undefined {
	if (count < 2) return undefined;
	const rowsPerEm = (drawSizePx * ROWS_PER_PX) / 1000;
	const correction = advances[start]! - widthsEm[start]! * rowsPerEm;
	for (let i = start + 1; i < start + count - 1; i++) {
		const error = advances[i]! - widthsEm[i]! * rowsPerEm;
		if (Math.abs(error - correction) > TC_TOLERANCE_ROWS) return undefined;
	}
	return Number((correction * ROW_PX * 0.75).toPrecision(3)) / 0.75;
}

/** Planned Word-grid placement for one drawn fragment on a line. */
export interface WordFragmentPlacement {
	xPx: number;
	adjustments: number[];
	characterSpacingPx: number;
}

interface PendingWord {
	key: number;
	startGlyph: number;
	glyphCount: number;
	topPx: number;
	allowUniformSpacing: boolean;
	resetPen?: true;
}

function changesPaint(previous: LayoutFragment, next: LayoutFragment): boolean {
	return (
		previous.runIndex !== next.runIndex &&
		(previous.color !== next.color ||
			previous.background !== next.background ||
			previous.underline !== next.underline ||
			previous.strike !== next.strike ||
			previous.kerningThresholdPt !== next.kerningThresholdPt ||
			previous.revisionSessionId !== next.revisionSessionId ||
			previous.formattingSessionId !== next.formattingSessionId)
	);
}

const fragmentKey = (xPx: number) => Math.round(xPx * 1000);

function baseCharacterSpacing(fragment: LayoutFragment, length: number): number {
	const spacing = fragment.characterSpacingPx ?? 0;
	if (!fragment.tagCut || !length) return spacing;
	const { level, tail } = fragment.tagCut;
	return spacing + ((level * length + tail) * ROW_PX) / length;
}

function resolveEligibleFont(
	fragment: LayoutFragment,
	text: string,
	fonts: PdfFontSet,
):
	| {
			font: PdfEmbeddedFont;
			sizePx: number;
			kern: number[] | undefined;
			shaped: readonly FontGlyphCluster[] | undefined;
			widths: number[] | undefined;
	  }
	| undefined {
	if (
		fragment.contentControlTag ||
		fragment.object ||
		fragment.leader ||
		fragment.smallCaps ||
		fragment.script ||
		(fragment.textScalePercent !== undefined && Math.abs(fragment.textScalePercent - 100) > 1e-6)
	)
		return undefined;
	const family = fragment.fontFamily ?? DEFAULT_FAMILY;
	const bold = !!fragment.bold;
	const italic = !!fragment.italic;
	if (isSymbolEncodedFont(family) && !fonts.pick(family, bold, italic, text)) return undefined;
	const ascii = encodeWinAnsi(text);
	if (!fonts.prefers(family) && ascii !== undefined) return undefined;
	const font = fonts.pick(family, bold, italic, text);
	if (!font) return undefined;
	const sizePt = fragment.fontSizePt ?? DEFAULT_FONT_SIZE_PT;
	const sizePx = (sizePt * 96) / 72;
	const chars = [...text];
	const length = chars.length;
	const spacing = fragment.characterSpacingPx ?? 0;
	const baseSpacing = baseCharacterSpacing(fragment, length);
	if (Math.abs(baseSpacing) > 1e-6) return undefined;
	const shaped = usesStandardLigatures(fragment.ligatures)
		? font.standardLigatures(text)
		: undefined;
	const widths = shaped?.map(({ glyph }) => font.font.advance(glyph) / font.font.unitsPerEm);
	const kerning = kerningMode(fragment.kerningThresholdPt, fragment.fontSizePt) === 'normal';
	const kern = !kerning
		? undefined
		: shaped
			? shaped.slice(1).map(({ glyph }, i) => font.kernGlyphs(shaped[i]!.glyph, glyph))
			: chars.slice(1).map((next, i) => font.kern(chars[i]!, next));
	const advance = widths?.reduce((sum, width) => sum + width, 0) ?? font.width(text);
	const natural = (advance + (kern?.reduce((sum, pair) => sum + pair, 0) ?? 0)) * sizePx;
	const target = fragment.widthPx - (fragment.kernAfterPx ?? 0) - spacing * length;
	if (!(natural > 0) || Math.abs(target / natural - 1) > 1e-3) return undefined;
	return { font, sizePx, kern, shaped, widths };
}

function planLine(
	line: LayoutLine,
	lineOriginXPx: number,
	fonts: PdfFontSet,
	pageWidthPx: number,
	paragraphXPx: number,
): Map<number, WordFragmentPlacement> {
	const placements = new Map<number, WordFragmentPlacement>();
	const fragments = line.fragments;
	const leading = hasSingleLeadingSpace(line);
	const textPieces = new Map<number, number>();
	for (const fragment of fragments)
		if (fragment.text.trim())
			textPieces.set(fragment.runIndex, (textPieces.get(fragment.runIndex) ?? 0) + 1);
	let runFont: PdfEmbeddedFont | undefined;
	let runSizePx = 0;
	let runStartXPx = 0;
	let runEndLayoutXPx = 0;
	let runNominal: number[] = [];
	let runBase: number[] = [];
	let runCut: number[] = [];
	let runWidthEm: number[] = [];
	let runWords: PendingWord[] = [];
	let previousPaint: { fragment: LayoutFragment; font: PdfEmbeddedFont } | undefined;

	const flush = () => {
		if (!runNominal.length) return;
		const drawPx = wordPdfPx(runSizePx);
		const advances = wordGlyphAdvances(runNominal, runBase);
		for (let i = 0; i < advances.length; i++) advances[i] = advances[i]! - runCut[i]!;
		let resets: Set<number> | undefined;
		for (const word of runWords) if (word.resetPen) (resets ??= new Set()).add(word.startGlyph);
		const { offsets } = wordPdfTjOffsets(advances, runWidthEm, drawPx, resets);
		let penPx = runStartXPx;
		let penRows = 0;
		let cursor = 0;
		let baselineTop = runWords[0]?.topPx ?? 0;
		for (const word of runWords) {
			while (cursor < word.startGlyph) {
				penPx += (runWidthEm[cursor]! / 1000) * drawPx - (offsets[cursor]! / 1000) * drawPx;
				penRows += advances[cursor]!;
				cursor++;
			}
			// Word starts a raised or lowered run at the device position of its first glyph.
			if (Math.abs(word.topPx - baselineTop) > 1e-6) {
				penPx = runStartXPx + penRows * ROW_PX;
				baselineTop = word.topPx;
			}
			// A paint change starts a new PDF text run at the shared device advance.
			if (word.resetPen)
				penPx = wordPdfTextOriginPx(advanceWordPdfColumnPx(runStartXPx, penRows, pageWidthPx));
			const startX = penPx;
			const spacing = word.allowUniformSpacing
				? wordPdfCharacterSpacing(advances, runWidthEm, drawPx, word.startGlyph, word.glyphCount)
				: undefined;
			const slice = offsets.slice(word.startGlyph, word.startGlyph + word.glyphCount);
			if (spacing !== undefined) slice.fill(0);
			for (let i = 0; i < word.glyphCount; i++) {
				const idx = word.startGlyph + i;
				penPx += (runWidthEm[idx]! / 1000) * drawPx - (offsets[idx]! / 1000) * drawPx;
				penRows += advances[idx]!;
			}
			cursor = word.startGlyph + word.glyphCount;
			placements.set(word.key, {
				xPx: startX,
				adjustments: slice,
				characterSpacingPx: spacing ?? 0,
			});
		}
		runFont = undefined;
		runNominal = [];
		runBase = [];
		runCut = [];
		runWidthEm = [];
		runWords = [];
		previousPaint = undefined;
	};

	for (let index = 0; index < fragments.length; index++) {
		const fragment = fragments[index]!;
		const text = cleanText(fragment.text);
		const whitespace = !text.trim();
		const leadingSpace = index === 0 && leading;
		if (whitespace && ((!runFont && !leadingSpace) || fragment.text !== ' ')) {
			flush();
			continue;
		}
		const resolved = resolveEligibleFont(fragment, text, fonts);
		if (!resolved) {
			flush();
			continue;
		}
		const { font, sizePx, kern, shaped, widths } = resolved;
		const sameSize = Math.abs(runSizePx - sizePx) <= 1e-6;
		const adjacent = Math.abs(fragment.xPx - runEndLayoutXPx) <= 0.05;
		// Weight and slant changes share a printer advance within a font family and size.
		if (runFont?.family !== font.family || !sameSize || !adjacent) {
			flush();
			if (whitespace && !leadingSpace) continue;
			runSizePx = sizePx;
			runStartXPx =
				wordPdfPositionalTextXPx(line, paragraphXPx, fragment.xPx, pageWidthPx) ??
				lineOriginXPx + fragment.xPx;
		}
		runFont = font;
		const ppem = row(sizePx * ROWS_PER_PX);
		const chars = [...text];
		const count = shaped?.length ?? chars.length;
		const startGlyph = runNominal.length;
		const tagCut = fragment.tagCut;
		const justification = (fragment.justificationPx ?? 0) * ROWS_PER_PX;
		for (let ci = 0; ci < count; ci++) {
			const cluster = shaped?.[ci];
			const w = widths?.[ci] ?? font.width(chars[ci]!);
			const pair = ci === count - 1 ? (fragment.kernAfterPx ?? 0) / sizePx : (kern?.[ci] ?? 0);
			runNominal.push((w + pair) * sizePx * ROWS_PER_PX + justification);
			runBase.push(roundWordPdfAdvance((w + pair) * ppem) + row(justification));
			runCut.push(tagCut ? tagCut.level + (ci >= count - tagCut.tail ? 1 : 0) : 0);
			runWidthEm.push(
				cluster
					? font.pdfGlyphWidth(cluster.glyph)
					: (font.pdfWidth?.(chars[ci]!) ?? Math.round(w * 1000)),
			);
		}
		if (whitespace) {
			// An additional preserved space stays in the device run between two words.
			runEndLayoutXPx = fragment.xPx + fragment.widthPx;
			continue;
		}
		let glyphCount = count;
		let endLayoutX = fragment.xPx + fragment.widthPx;
		const next = fragments[index + 1];
		const spaced = !!next?.text && !next.object && !next.text.trim() && !/\s$/.test(text);
		if (spaced && next) {
			const gap = Math.max(0, next.xPx + next.widthPx - fragment.xPx - fragment.widthPx);
			if (gap > 0) {
				const spaceCut = next.tagCut ? next.tagCut.level + next.tagCut.tail : 0;
				const spaceNominal = (gap + spaceCut * ROW_PX) * ROWS_PER_PX;
				const spaceWidth = font.width(' ');
				const kernedSpace = spaceWidth + (next.kernAfterPx ?? 0) / sizePx;
				const naturalSpace = kernedSpace * sizePx * ROWS_PER_PX;
				// Word rounds the added justification independently of the space glyph.
				const stretch =
					next.justificationPx === undefined ? undefined : row(next.justificationPx * ROWS_PER_PX);
				runNominal.push(spaceNominal);
				runBase.push(
					stretch !== undefined
						? roundWordPdfAdvance(kernedSpace * ppem) + stretch
						: Math.abs(spaceNominal - naturalSpace) < 1e-3
							? roundWordPdfAdvance(kernedSpace * ppem)
							: Math.round(spaceNominal),
				);
				runCut.push(spaceCut);
				runWidthEm.push(font.pdfWidth?.(' ') ?? Math.round(spaceWidth * 1000));
				glyphCount++;
				endLayoutX = next.xPx + next.widthPx;
				index++;
			}
		}
		runWords.push({
			key: fragmentKey(fragment.xPx),
			startGlyph,
			glyphCount,
			topPx: fragment.topPx ?? 0,
			allowUniformSpacing: !tagCut && textPieces.get(fragment.runIndex) === 1,
			...(previousPaint &&
			(previousPaint.font !== font || changesPaint(previousPaint.fragment, fragment))
				? { resetPen: true }
				: {}),
		});
		previousPaint = { fragment, font };
		runEndLayoutXPx = endLayoutX;
	}
	flush();
	return placements;
}

let cachedLine: LayoutLine | undefined;
let cachedFonts: PdfFontSet | undefined;
let cachedPageWidthPx = 0;
let cachedPlan: Map<number, WordFragmentPlacement> | undefined;

/**
 * Returns Word's continuous line-grid `xPx` and per-glyph `TJ` offsets for `fragment` on `line`,
 * when the fragment uses an embedded font eligible for Word's advance rule (#382, #415).
 */
export function wordFragmentPlacement(
	line: LayoutLine,
	fragment: LayoutFragment,
	shiftedXPx: number,
	fonts: PdfFontSet,
	pageWidthPx: number,
	paragraphXPx = shiftedXPx - fragment.xPx,
): WordFragmentPlacement | undefined {
	if (line !== cachedLine || fonts !== cachedFonts || pageWidthPx !== cachedPageWidthPx) {
		cachedLine = line;
		cachedFonts = fonts;
		cachedPageWidthPx = pageWidthPx;
		cachedPlan = planLine(line, shiftedXPx - fragment.xPx, fonts, pageWidthPx, paragraphXPx);
	}
	return cachedPlan?.get(fragmentKey(fragment.xPx));
}

/** Applies Word's line-grid placement to `options` when eligible and returns the drawing `xPx`. */
export function applyWordPlacement(
	line: LayoutLine | undefined,
	fragment: LayoutFragment,
	x: number,
	shown: string,
	options: PdfTextSpacing,
	fonts: PdfFontSet,
	pageWidthPx: number,
	paragraphXPx?: number,
): number {
	if (!line || Math.abs((options.scale ?? 100) - 100) >= 0.1) return x;
	const placed = wordFragmentPlacement(line, fragment, x, fonts, pageWidthPx, paragraphXPx);
	if (!placed || placed.adjustments.length !== (options.glyphs?.length ?? [...shown].length))
		return x;
	options.character = placed.characterSpacingPx;
	options.scale = 100;
	options.adjustments = placed.adjustments;
	delete options.kerning;
	delete options.word;
	return placed.xPx;
}
