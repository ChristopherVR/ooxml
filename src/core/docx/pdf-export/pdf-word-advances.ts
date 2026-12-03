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
import type { PdfCidFont } from '../../pdf/write/pdf-cid-font';
import type { PdfEmbeddedFont, PdfFontSet } from '../../pdf/write/pdf-embedded-font';
import type { PdfTextSpacing } from '../../pdf/write/pdf-vector';
import type { GlyphCluster } from '../../text/truetype/ligature-substitution';
import type { CompatibilityGeneration } from '../compatibility';
import { encodeWinAnsi } from '../../pdf/write/pdf-fonts';
import { isSymbolEncodedFont } from '../../text/index';
import { roundWordPdfAdvance } from './pdf-units';
import { pdfLigatureGlyphs } from './pdf-ligatures';
import {
	wordPdfFontSizePx,
	wordPdfTextRunColumnPx,
	wordTextRunStartColumn,
} from './pdf-word-baseline';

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
/** Native equal-width runs retain their base spacing when nominal advances stay near a device row. */
const TC_BASE_DRIFT_ROWS = 1 / 6;
const DEFAULT_FAMILY = 'Calibri';
const DASH = /^[-\u2013\u2014]$/;

const row = (value: number) => Math.floor(value + 0.5 + 1e-9);
const cleanText = (text: string) => text.replace(/[\t\n\r]/g, ' ').replaceAll('\uFE0F', '');

/**
 * Word 16's integer 1/600 inch glyph advances for a contiguous run of glyphs (issue #382).
 *
 * Each glyph starts with `baseRows[i]` (its advance at the drawn ppem rounded to whole rows).
 * Glyphs on non-justified lines are grouped into maximal chunks whose nominal right edge rounds
 * below column 1,024. The justified path uses the unrounded limit with its stretched advances.
 * - Inside a chunk (`i < chunkEnd - 1`), Word checks the next glyph's right edge against the
 *   chunk's nominal right edge (`x + base[i] + base[i+1] - floor((nom + nom[i] + nom[i+1]) *
 *   (1 + 1/12800) + 0.5)`): if `>= 2` it takes 1 row off `adv[i]`; if `<= -2` it adds 1 row.
 * - At the end of a complete chunk (`chunkEnd < n`), the last glyph absorbs the remainder so the
 *   chunk reaches the same scaled nominal target, and the next chunk restarts from 0.
 * - The final glyph of a trailing incomplete chunk normally keeps `baseRows[i]`. For a background
 *   ending at the line edge, Word also snaps the last chunk's right edge.
 */
export function wordGlyphAdvances(
	nominalRows: readonly number[],
	baseRows: readonly number[],
	options?: { snapFinalChunk?: boolean; justified?: boolean },
): number[] {
	const count = nominalRows.length;
	const advances = baseRows.slice();
	let chunkStart = 0;
	while (chunkStart < count) {
		let chunkNominal = 0;
		let chunkEnd = chunkStart;
		while (chunkEnd < count) {
			const edge = chunkNominal + nominalRows[chunkEnd]!;
			const exceedsLimit = options?.justified ? edge > CHUNK_ROWS : row(edge) >= CHUNK_ROWS;
			if (chunkEnd > chunkStart && exceedsLimit) break;
			chunkNominal = edge;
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
			} else if (chunkEnd < count || options?.snapFinalChunk) {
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
	characterSpacingPx = 0,
): { offsets: number[]; penDeltaPx: number } {
	const offsets: number[] = [];
	let accRows = 0;
	let penDeltaPx = 0;
	for (let i = 0; i < advanceRows.length; i++) {
		const widthPx = (widthsEm[i]! / 1000) * drawSizePx + characterSpacingPx;
		accRows += widthPx * ROWS_PER_PX - advanceRows[i]!;
		let tj = 0;
		if (Math.abs(accRows) >= TJ_THRESHOLD_ROWS) {
			const accEm = (accRows / ROWS_PER_PX / drawSizePx) * 1000;
			const candidate = Math.trunc(accEm + 0.5);
			if (Math.abs(accEm) > 3 + 1e-9) {
				tj = candidate;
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
	matrixRestarts?: { offset: number; xPx: number; characterSpacingPx: number }[];
	backgroundColumns?: { start: number; end: number };
}

interface PendingWord {
	key: number;
	startGlyph: number;
	glyphCount: number;
	allowUniformSpacing: boolean;
	inlineMatrixStarts?: number[];
	background?: true;
	closeBackground?: true;
}

interface TextGroup {
	start: number;
	background: boolean;
}

/** PDF matrices restart at format boundaries along a single device advance sequence. */
function splitWordPositions(
	advances: readonly number[],
	baseRows: readonly number[],
	widthsEm: readonly number[],
	groups: readonly TextGroup[],
	drawPx: number,
	firstColumn: number,
	pageWidthPx: number,
): { offsets: number[]; positions: number[]; spacing: number[] } {
	const offsets: number[] = [];
	const positions: number[] = [];
	const spacing: number[] = [];
	let deviceRows = 0;
	for (const [index, { start, background }] of groups.entries()) {
		const end = groups[index + 1]?.start ?? advances.length;
		const widths = widthsEm.slice(start, end);
		const equalWidths = widths.every((width) => width === widths[0]);
		const characterSpacing =
			equalWidths || background
				? (wordPdfCharacterSpacing(
						equalWidths ? baseRows : advances,
						widthsEm,
						drawPx,
						start,
						end - start,
					) ?? 0)
				: 0;
		const groupOffsets = wordPdfTjOffsets(
			advances.slice(start, end),
			widths,
			drawPx,
			characterSpacing,
		).offsets;
		let x = wordPdfTextRunColumnPx(firstColumn + deviceRows, pageWidthPx);
		for (let i = start; i < end; i++) {
			const offset = groupOffsets[i - start]!;
			offsets.push(offset);
			positions.push(x);
			spacing.push(characterSpacing);
			deviceRows += advances[i]!;
			x += ((widthsEm[i]! - offset) / 1000) * drawPx + characterSpacing;
		}
	}
	return { offsets, positions, spacing };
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
			chars: string[];
			shaped: GlyphCluster[] | undefined;
			kerns: number[] | undefined;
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
	const shaped = pdfLigatureGlyphs(font, text, fragment.ligatures);
	const chars = shaped?.map(({ text }) => text) ?? [...text];
	const kerns =
		kerningMode(fragment.kerningThresholdPt, fragment.fontSizePt) === 'normal' && font.kern
			? chars.map((char, index) => {
					const next = chars[index + 1];
					if (next === undefined) return 0;
					return shaped
						? font.kernGlyphs(shaped[index]!.glyph, shaped[index + 1]!.glyph)
						: font.kern(char, next);
				})
			: undefined;
	const sizePt = fragment.fontSizePt ?? DEFAULT_FONT_SIZE_PT;
	const sizePx = (sizePt * 96) / 72;
	const length = chars.length;
	const spacing = fragment.characterSpacingPx ?? 0;
	const baseSpacing = baseCharacterSpacing(fragment, length);
	if (Math.abs(baseSpacing) > 1e-6) return undefined;
	const natural =
		((shaped?.reduce((width, cluster) => width + font.glyphWidth(cluster.glyph), 0) ??
			font.width(text)) +
			(kerns?.reduce((width, kern) => width + kern, 0) ?? 0)) *
		sizePx;
	const target = fragment.widthPx - (fragment.kernAfterPx ?? 0) - spacing * length;
	if (!(natural > 0) || Math.abs(target / natural - 1) > 1e-3) return undefined;
	return { font, sizePx, chars, shaped, kerns };
}

function planLine(
	line: LayoutLine,
	lineOriginXPx: number,
	fonts: PdfFontSet,
	paragraphXPx: number,
	pageWidthPx: number,
	pageHeightPx: number,
	compatibility: CompatibilityGeneration,
): Map<number, WordFragmentPlacement> {
	const placements = new Map<number, WordFragmentPlacement>();
	const fragments = line.fragments;
	const textPieces = new Map<number, number>();
	for (const fragment of fragments)
		if (fragment.text.trim())
			textPieces.set(fragment.runIndex, (textPieces.get(fragment.runIndex) ?? 0) + 1);
	let runFont: PdfCidFont | undefined;
	let runSizePx = 0;
	let runStartXPx = 0;
	let runStartLayoutXPx = 0;
	let runEndLayoutXPx = 0;
	let runNominal: number[] = [];
	let runBase: number[] = [];
	let runCut: number[] = [];
	let runWidthEm: number[] = [];
	let runWords: PendingWord[] = [];
	let groups: TextGroup[] = [];
	let previousFace: PdfCidFont | undefined;
	let previousProperties: string | undefined;
	let previousColor: string | undefined;
	let previousTopPx = 0;
	let groupStartsWithSpace = false;
	let previousDash = false;

	const recordGroup = (
		fragment: LayoutFragment,
		face: PdfCidFont,
		dash: boolean,
		space = false,
	) => {
		// Word restarts the PDF matrix on both sides of a dash sequence.
		if (
			!groups.length ||
			face !== previousFace ||
			previousDash !== dash ||
			fragment.textRunProperties !== previousProperties ||
			fragment.color !== previousColor ||
			Math.abs((fragment.topPx ?? 0) - previousTopPx) > 1e-6 ||
			(groupStartsWithSpace && !space)
		) {
			groups.push({ start: runNominal.length, background: !!fragment.background });
			previousFace = face;
			previousProperties = fragment.textRunProperties;
			previousColor = fragment.color;
			previousTopPx = fragment.topPx ?? 0;
			groupStartsWithSpace = space;
		}
		previousDash = dash;
	};

	const flush = () => {
		if (!runWords.length) return;
		const drawPx = wordPdfFontSizePx(runSizePx, pageHeightPx);
		const advances = wordGlyphAdvances(runNominal, runBase, {
			snapFinalChunk: !!runWords.at(-1)?.closeBackground,
			justified: !!line.justifyAlign,
		});
		for (let i = 0; i < advances.length; i++) advances[i] = advances[i]! - runCut[i]!;
		const split =
			groups.length > 1 && pageWidthPx > 0
				? splitWordPositions(
						advances,
						runBase,
						runWidthEm,
						groups,
						drawPx,
						wordTextRunStartColumn(line, paragraphXPx, runStartLayoutXPx),
						pageWidthPx,
					)
				: undefined;
		const onlyWord = runWords.length === 1 ? runWords[0] : undefined;
		const baseSpacing =
			!split &&
			onlyWord?.allowUniformSpacing &&
			Math.abs(runBase[0]! - runNominal[0]!) < TC_BASE_DRIFT_ROWS &&
			runNominal.every((width) => width === runNominal[0]) &&
			runWidthEm.every((width) => width === runWidthEm[0])
				? wordPdfCharacterSpacing(runBase, runWidthEm, drawPx, 0, runWidthEm.length)
				: undefined;
		const offsets =
			split?.offsets ?? wordPdfTjOffsets(advances, runWidthEm, drawPx, baseSpacing).offsets;
		let deviceColumn =
			pageWidthPx > 0 && runWords.some((word) => word.background)
				? wordTextRunStartColumn(line, paragraphXPx, runStartLayoutXPx)
				: undefined;
		let penPx = runStartXPx;
		let cursor = 0;
		for (const word of runWords) {
			while (cursor < word.startGlyph) {
				penPx += (runWidthEm[cursor]! / 1000) * drawPx - (offsets[cursor]! / 1000) * drawPx;
				if (deviceColumn !== undefined) deviceColumn += advances[cursor]!;
				cursor++;
			}
			const startX = split?.positions[cursor] ?? penPx;
			const startColumn = deviceColumn;
			const spacing =
				!split && baseSpacing === undefined && word.allowUniformSpacing
					? wordPdfCharacterSpacing(advances, runWidthEm, drawPx, word.startGlyph, word.glyphCount)
					: undefined;
			const slice = offsets.slice(word.startGlyph, word.startGlyph + word.glyphCount);
			if (spacing !== undefined) slice.fill(0);
			for (let i = 0; i < word.glyphCount; i++) {
				const idx = word.startGlyph + i;
				penPx += (runWidthEm[idx]! / 1000) * drawPx - (offsets[idx]! / 1000) * drawPx;
				if (deviceColumn !== undefined) deviceColumn += advances[idx]!;
			}
			cursor = word.startGlyph + word.glyphCount;
			placements.set(word.key, {
				xPx: startX,
				adjustments: slice,
				characterSpacingPx: split?.spacing[word.startGlyph] ?? baseSpacing ?? spacing ?? 0,
				...(split && word.inlineMatrixStarts
					? {
							matrixRestarts: word.inlineMatrixStarts.map((start) => ({
								offset: start - word.startGlyph,
								xPx: split.positions[start]!,
								characterSpacingPx: split.spacing[start]!,
							})),
						}
					: {}),
				...(word.background && startColumn !== undefined && deviceColumn !== undefined
					? { backgroundColumns: { start: startColumn, end: deviceColumn } }
					: {}),
			});
		}
		runFont = undefined;
		runNominal = [];
		runBase = [];
		runCut = [];
		runWidthEm = [];
		runWords = [];
		groups = [];
	};

	for (let index = 0; index < fragments.length; index++) {
		const fragment = fragments[index]!;
		const text = cleanText(fragment.text);
		const repeatedSpace = text === ' ' && fragments[index - 1]?.text === ' ';
		if (!text.trim() && !repeatedSpace) {
			flush();
			continue;
		}
		const resolved = resolveEligibleFont(fragment, text, fonts);
		if (!resolved) {
			flush();
			continue;
		}
		const { font, sizePx, chars, shaped, kerns } = resolved;
		// Justified text keeps one printer advance across faces of the same family and size.
		const continuesFace =
			runFont === font || (line.justifyAlign && runFont?.family === font.family);
		if (
			!continuesFace ||
			Math.abs(runSizePx - sizePx) > 1e-6 ||
			Math.abs(fragment.xPx - runEndLayoutXPx) > 0.05
		) {
			flush();
			runSizePx = sizePx;
			runStartLayoutXPx = fragment.xPx;
			runStartXPx =
				pageWidthPx > 0 && fragments[index - 1]?.tab
					? wordPdfTextRunColumnPx(
							wordTextRunStartColumn(line, paragraphXPx, runStartLayoutXPx),
							pageWidthPx,
						)
					: lineOriginXPx + fragment.xPx;
		}
		runFont = font;
		const ppem = row(sizePx * ROWS_PER_PX);
		// Word rounds the shaped Calibri advance, including kerning, in both compatibility modes.
		const roundKernedPair = kerns !== undefined && font.family.toLowerCase() === 'calibri';
		// Native Calibri, Arial, Times New Roman and Aptos round up at 0.46 of a row
		// in legacy compatibility modes. The 11 pt Calibri and Carlito path also uses
		// a fractional step at other compatibility settings.
		const roundDevice =
			compatibility === 'legacy' && /^(Calibri|Arial|Times New Roman|Aptos)$/i.test(font.family)
				? (advance: number) => Math.floor(advance + 0.54)
				: ppem === 92 && /^(Calibri|Carlito)$/i.test(font.family)
					? roundWordPdfAdvance
					: Math.round;
		const startGlyph = runNominal.length;
		let inlineMatrixStarts: number[] | undefined;
		const tagCut = fragment.tagCut;
		const standaloneDash = /^[-\u2013\u2014]+$/.test(text);
		const lastOnLine = index === fragments.length - 1;
		for (let ci = 0; ci < chars.length; ci++) {
			const char = chars[ci]!;
			const insertedHyphen = line.autoHyphenated && lastOnLine && ci === chars.length - 1;
			// Number ranges still need their native advance rule at dash boundaries.
			const dash =
				DASH.test(char) &&
				!fragment.nonBreakingHyphen &&
				!insertedHyphen &&
				(standaloneDash || !/\p{Nd}/u.test(chars[ci - 1] ?? ''));
			if (ci === 0 || dash !== previousDash) {
				if (ci) (inlineMatrixStarts ??= []).push(runNominal.length);
				recordGroup(fragment, font, dash, repeatedSpace);
			}
			const glyph = shaped?.[ci]?.glyph;
			const w = glyph === undefined ? font.width(char) : font.glyphWidth(glyph);
			const kern =
				ci === chars.length - 1 ? (fragment.kernAfterPx ?? 0) / sizePx : (kerns?.[ci] ?? 0);
			runNominal.push((w + kern) * sizePx * ROWS_PER_PX);
			runBase.push(
				roundKernedPair
					? Math.round((w + kern) * ppem)
					: roundDevice(w * ppem) + Math.round(kern * ppem),
			);
			runCut.push(tagCut ? tagCut.level + (ci >= chars.length - tagCut.tail ? 1 : 0) : 0);
			runWidthEm.push(
				glyph === undefined
					? (font.pdfWidth?.(char) ?? Math.round(w * 1000))
					: font.pdfGlyphWidth(glyph),
			);
		}
		let glyphCount = chars.length;
		let endLayoutX = fragment.xPx + fragment.widthPx;
		const next = fragments[index + 1];
		const spaced = !!next?.text && !next.object && !next.text.trim() && !/\s$/.test(text);
		if (spaced && next) {
			const gap = Math.max(0, next.xPx + next.widthPx - fragment.xPx - fragment.widthPx);
			if (gap > 0) {
				recordGroup(next, font, false, true);
				const spaceCut = next.tagCut ? next.tagCut.level + next.tagCut.tail : 0;
				const spaceNominal = (gap + spaceCut * ROW_PX) * ROWS_PER_PX;
				const spaceWidth = font.width(' ');
				const naturalSpace = spaceWidth * sizePx * ROWS_PER_PX;
				const deviceSpace = roundDevice(spaceWidth * ppem);
				const stretch = spaceNominal - naturalSpace;
				// Word adds whole printer columns of justification to the rounded space glyph.
				runNominal.push(spaceNominal);
				runBase.push(
					line.justifyAlign
						? deviceSpace + Math.round(stretch)
						: Math.abs(stretch) < 1e-3
							? deviceSpace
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
			...(inlineMatrixStarts ? { inlineMatrixStarts } : {}),
			allowUniformSpacing: !tagCut && textPieces.get(fragment.runIndex) === 1,
			...(fragment.background && !spaced ? { background: true } : {}),
			...(fragment.background && lastOnLine ? { closeBackground: true } : {}),
		});
		runEndLayoutXPx = endLayoutX;
	}
	flush();
	return placements;
}

let cachedLine: LayoutLine | undefined;
let cachedFonts: PdfFontSet | undefined;
let cachedPlan: Map<number, WordFragmentPlacement> | undefined;
let cachedHeightPx: number | undefined;
let cachedCompatibility: CompatibilityGeneration | undefined;

/** Printable background bounds use the physical glyph advances, before PDF text rounding. */
export function wordLineBackgroundColumns(
	line: LayoutLine,
	fonts: PdfFontSet,
	paragraphXPx: number,
	pageWidthPx: number,
	pageHeightPx: number,
	compatibility: CompatibilityGeneration,
): (fragment: LayoutFragment) => WordFragmentPlacement['backgroundColumns'] {
	const plan = planLine(
		line,
		paragraphXPx,
		fonts,
		paragraphXPx,
		pageWidthPx,
		pageHeightPx,
		compatibility,
	);
	return (fragment) => plan.get(fragmentKey(fragment.xPx))?.backgroundColumns;
}

/**
 * Returns Word's continuous line-grid `xPx` and per-glyph `TJ` offsets for `fragment` on `line`,
 * when the fragment uses an embedded font eligible for Word's advance rule (#382, #415).
 */
export function wordFragmentPlacement(
	line: LayoutLine,
	fragment: LayoutFragment,
	shiftedXPx: number,
	fonts: PdfFontSet,
	paragraphXPx = 0,
	pageWidthPx = 0,
	pageHeightPx = 0,
	compatibility: CompatibilityGeneration = 'legacy',
): WordFragmentPlacement | undefined {
	if (
		line !== cachedLine ||
		fonts !== cachedFonts ||
		pageHeightPx !== cachedHeightPx ||
		compatibility !== cachedCompatibility
	) {
		cachedLine = line;
		cachedFonts = fonts;
		cachedHeightPx = pageHeightPx;
		cachedCompatibility = compatibility;
		cachedPlan = planLine(
			line,
			shiftedXPx - fragment.xPx,
			fonts,
			paragraphXPx,
			pageWidthPx,
			pageHeightPx,
			compatibility,
		);
	}
	return cachedPlan?.get(fragmentKey(fragment.xPx));
}

/** Applies Word's line-grid spacing to `options` and returns the placement when eligible. */
export function applyWordPlacement(
	line: LayoutLine | undefined,
	fragment: LayoutFragment,
	x: number,
	shown: string,
	options: PdfTextSpacing,
	fonts: PdfFontSet,
	paragraphXPx: number,
	pageWidthPx: number,
	pageHeightPx: number,
	compatibility: CompatibilityGeneration,
): WordFragmentPlacement | undefined {
	if (!line || Math.abs((options.scale ?? 100) - 100) >= 0.1) return undefined;
	const placed = wordFragmentPlacement(
		line,
		fragment,
		x,
		fonts,
		paragraphXPx,
		pageWidthPx,
		pageHeightPx,
		compatibility,
	);
	if (!placed || placed.adjustments.length !== (options.glyphs?.length ?? [...shown].length))
		return undefined;
	options.character = placed.characterSpacingPx;
	options.scale = 100;
	options.adjustments = placed.adjustments;
	delete options.kerning;
	delete options.word;
	return placed;
}
