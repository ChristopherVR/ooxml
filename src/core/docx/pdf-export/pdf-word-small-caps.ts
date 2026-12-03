import { smallCapsRuns } from '../caps-display';
import type { LayoutFontSpec, LayoutFragment, LayoutLine } from '../layout/index';
import type { PdfFontSet } from '../../pdf/write/pdf-embedded-font';
import { wordPdfColumnRows, wordPdfPageColumnPx } from './pdf-word-baseline';
import { roundWordPdfAdvance, wordPdfPx } from './pdf-units';
import {
	wordGlyphAdvances,
	wordPdfCharacterSpacing,
	wordPdfTjOffsets,
	type WordFragmentPlacement,
} from './pdf-word-advances';

const ROW_PX = 96 / 600;
const toRows = (px: number) => px / ROW_PX;
const row = (px: number) => Math.floor(toRows(px) + 0.5 + 1e-9);

interface SmallCapsPdfPiece extends WordFragmentPlacement {
	text: string;
	sizePx: number;
}

export type SmallCapsPdfLine = Map<number, SmallCapsPdfPiece[]>;

/**
 * Word positions the size changes within a small-caps run on the same continuous device grid.
 * The PDF character spacing and corrections start over at each size change.
 */
export function planWordSmallCapsLine(
	line: LayoutLine,
	first: LayoutFragment,
	font: LayoutFontSpec,
	paragraphXPx: number,
	pageWidthPx: number,
	fonts: PdfFontSet,
): SmallCapsPdfLine | undefined {
	if (
		!first.smallCaps ||
		!first.text.trim() ||
		font.kerning === 'normal' ||
		!fonts.has(font.family)
	)
		return undefined;
	const fragments = line.fragments;
	const ownerXPx: number[] = [];
	let owner = first.xPx;
	let pen = first.xPx;
	for (const frag of fragments) {
		if (
			!frag.smallCaps ||
			frag.fontFamily !== first.fontFamily ||
			frag.fontSizePt !== first.fontSizePt ||
			frag.bold !== first.bold ||
			frag.italic !== first.italic ||
			frag.color !== first.color ||
			frag.kerningThresholdPt !== first.kerningThresholdPt ||
			frag.script ||
			frag.leader ||
			frag.object ||
			frag.bidiDirection ||
			frag.contentControlTag ||
			frag.tagCut ||
			(frag.textScalePercent !== undefined && frag.textScalePercent !== 100) ||
			frag.characterSpacingPx ||
			frag.kernAfterPx ||
			Math.abs(pen - frag.xPx) > 1e-3
		)
			return undefined;
		// The preceding word owns a space so PDF extraction and tagging keep it with the text.
		if (frag.text.trim()) owner = frag.xPx;
		for (const _ of frag.text) ownerXPx.push(owner);
		pen += frag.widthPx;
	}
	const text = fragments.map((frag) => frag.text).join('');
	if (/[^\x20-\x7e]/.test(text)) return undefined;
	const runs = smallCapsRuns(text, font.sizePx);
	if (runs.length < 2) return undefined;
	const face = fonts.pick(font.family, !!font.bold, !!font.italic, text.toUpperCase());
	if (!face) return undefined;

	const nominal: number[] = [];
	const base: number[] = [];
	const ems: number[] = [];
	for (const run of runs) {
		for (const char of run.text) {
			const width = face.width(char);
			nominal.push(toRows(width * run.sizePx));
			base.push(roundWordPdfAdvance(width * row(run.sizePx)));
			ems.push(face.pdfWidth?.(char) ?? Math.round(width * 1000));
		}
	}
	const nominalWidth = nominal.reduce((sum, width) => sum + width, 0);
	if (Math.abs(pen - first.xPx - nominalWidth * ROW_PX) > 0.05) return undefined;
	const advances = wordGlyphAdvances(nominal, base);
	let startRow = wordPdfColumnRows(paragraphXPx + first.xPx);
	const alignment = line.smallCapsAlignment;
	if (alignment) {
		const left = wordPdfColumnRows(paragraphXPx + alignment.leftPx);
		const right = wordPdfColumnRows(paragraphXPx + alignment.rightPx);
		const extra = Math.max(0, right - left - Math.round(nominalWidth));
		startRow = left + (alignment.kind === 'center' ? Math.floor(extra / 2) : extra);
	}
	const pieces: SmallCapsPdfLine = new Map();
	let glyph = 0;
	for (const { text, sizePx } of runs) {
		const count = text.length;
		const drawPx = wordPdfPx(sizePx);
		const characterSpacingPx = wordPdfCharacterSpacing(advances, ems, drawPx, glyph, count);
		const widths = advances.slice(glyph, glyph + count);
		const adjustments =
			characterSpacingPx === undefined
				? wordPdfTjOffsets(widths, ems.slice(glyph, glyph + count), drawPx).offsets
				: [];
		// Word writes the page coordinate in points, to five significant digits.
		const columnPx = wordPdfPageColumnPx(startRow * ROW_PX, pageWidthPx);
		let xPx = Number((columnPx * 0.75).toPrecision(5)) / 0.75;
		startRow += widths.reduce((sum, width) => sum + width, 0);
		for (let start = 0; start < count;) {
			const owner = ownerXPx[glyph + start]!;
			let end = start + 1;
			while (end < count && ownerXPx[glyph + end] === owner) end++;
			const piece = {
				text: text.slice(start, end),
				sizePx,
				xPx,
				characterSpacingPx: characterSpacingPx ?? 0,
				adjustments: adjustments.slice(start, end),
			};
			const placed = pieces.get(owner);
			if (placed) placed.push(piece);
			else pieces.set(owner, [piece]);
			for (let i = start; i < end; i++)
				xPx +=
					((ems[glyph + i]! - (adjustments[i] ?? 0)) * drawPx) / 1000 + piece.characterSpacingPx;
			start = end;
		}
		glyph += count;
	}
	return pieces;
}
