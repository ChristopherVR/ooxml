import type { TextRun } from '../model';
import { rubyRuns, type RubyGuide } from '../ruby';
import type { LayoutObject, LayoutRun } from './input';
import { inlineTextLine, overstrikeObject } from './legacy-eq';
import type { TextMeasurer } from './measure';
import { fontOf } from './paragraph-tokens';
import type { LayoutLine, LayoutParagraphBox } from './result';
import { graphemesOf, isEastAsianChar } from './text-breaks';
import { ptToPx } from './units';

interface Reading {
	line: LayoutLine;
	widthPx: number;
	advancePx: number;
	tone: boolean;
}

/** A Latin reading runs downwards, with the first character at the top. */
function clockwise(line: LayoutLine, length: number): LayoutLine {
	const widthPx = line.heightPx;
	const heightPx = length;
	const object: LayoutObject = {
		partName: '',
		contentType: '',
		widthPx,
		heightPx,
		inlineText: {
			widthPx,
			heightPx,
			rotation: 90,
			frame: { xPx: 0, yPx: 0, widthPx, heightPx },
			blocks: [
				{ kind: 'paragraph', blockId: 'ruby-latin', yPx: 0, heightPx: widthPx, lines: [line] },
			],
		},
	};
	return {
		yPx: 0,
		heightPx,
		sourceStart: line.sourceStart,
		sourceEnd: line.sourceEnd,
		fragments: [{ text: '', xPx: 0, topPx: 0, widthPx, runIndex: 0, object }],
	};
}

// Word 16 PDF column advances (pt per pt of reading size). These three faces have
// substantial leading even when the host has only a substitute for the font.
const READING_COLUMN_EM: ReadonlyMap<string, number> = new Map([
	['yu mincho', 1.713],
	['microsoft jhenghei', 1.77],
	['mingliu', 1.34],
]);

/** Upright graphemes take one em each. Keep contiguous sideways text together for shaping. */
function readingColumn(annotation: LayoutRun[], measurer: TextMeasurer) {
	const parts: Reading[] = [];
	let columnPx = 0;
	let lengthPx = 0;
	let bopomofo = false;
	for (const run of annotation) {
		const font = fontOf(run);
		const em = font.sizePx;
		const columnEm = READING_COLUMN_EM.get(
			(font.authoredFamily ?? font.family).trim().toLowerCase(),
		);
		const place = (text: string, kind: 'sideways' | 'upright' | 'tone' | 'neutral') => {
			if (!text) return;
			const row = inlineTextLine(
				'ruby-reading',
				[{ ...run, text, sourceLength: text.length }],
				measurer,
			);
			if (!row) return;
			const { line, widthPx } = row;
			const tone = kind === 'tone';
			// Word turns the neutral dot in its own full-height cell.
			const advancePx = tone ? 0 : kind === 'sideways' ? widthPx : em;
			// In the Word controls the reading column takes the line height plus about
			// 0.04 em (6 pt MS Mincho: 7.78 pt line, 8.04 pt column).
			columnPx = Math.max(columnPx, columnEm ? em * columnEm : line.heightPx + em * 0.04);
			parts.push(
				kind === 'upright' || tone
					? { line, widthPx, advancePx, tone }
					: { line: clockwise(line, advancePx), widthPx: line.heightPx, advancePx, tone },
			);
			lengthPx += advancePx;
		};
		let sideways = '';
		for (const ch of graphemesOf(run.text)) {
			const tone = bopomofo && /^[ˊˇˋ]$/u.test(ch);
			if (isEastAsianChar(ch) || tone || ch === '˙') {
				place(sideways, 'sideways');
				sideways = '';
				place(ch, tone ? 'tone' : ch === '˙' ? 'neutral' : 'upright');
			} else sideways += ch;
			bopomofo = /^\p{Script=Bopomofo}/u.test(ch);
		}
		place(sideways, 'sideways');
	}
	return { parts, lengthPx, columnPx };
}

/** A rightVertical guide is a single inline object. The two tiers share a
 * vertical centre regardless of hpsRaise. Word 16 tightens each base character by
 * 1/10 of the surrounding em, even when the base and reading specify their own sizes. */
function verticalRubyObject(
	baseRuns: LayoutRun[],
	annotation: LayoutRun[],
	surroundingPt: number,
	measurer: TextMeasurer,
): LayoutObject | undefined {
	const tighten = ptToPx(surroundingPt) / 10;
	const base = inlineTextLine(
		'ruby-base',
		baseRuns.map((run) => ({
			...run,
			characterSpacingPx: (run.characterSpacingPx ?? 0) - tighten,
		})),
		measurer,
	);
	if (!base || base.widthPx <= 0) return undefined;

	const { parts, lengthPx, columnPx } = readingColumn(annotation, measurer);
	if (!parts.length || !lengthPx) return undefined;
	const blocks: LayoutParagraphBox[] = [
		{
			kind: 'paragraph',
			blockId: 'ruby-base',
			xPx: 0,
			yPx: 0,
			heightPx: base.line.heightPx,
			lines: [base.line],
		},
	];
	let y = (base.line.heightPx - lengthPx) / 2;
	let top = 0;
	let bottom = base.line.heightPx;
	for (const [index, { line, widthPx, advancePx, tone }] of parts.entries()) {
		let xPx = base.widthPx + (columnPx - widthPx) / 2;
		let yPx = y + (advancePx - line.heightPx) / 2;
		if (tone && index > 0) {
			// A Bopomofo tone sits alongside the final letter, without an extra cell.
			const previous = blocks[index]!;
			const em = parts[index - 1]!.advancePx;
			xPx = previous.xPx! + 0.6 * em;
			yPx = previous.yPx + (previous.lines[0]!.baselinePx ?? 0) - (line.baselinePx ?? 0) - 0.6 * em;
		}
		blocks.push({
			kind: 'paragraph',
			blockId: 'ruby-rt-' + index,
			xPx,
			yPx,
			heightPx: line.heightPx,
			lines: [line],
		});
		top = Math.min(top, yPx);
		bottom = Math.max(bottom, yPx + line.heightPx);
		y += advancePx;
	}
	for (const block of blocks) block.yPx -= top;
	const widthPx = base.widthPx + columnPx;
	const heightPx = bottom - top;
	return {
		partName: '',
		contentType: '',
		widthPx,
		heightPx,
		descentPx: bottom - (base.line.baselinePx ?? base.line.heightPx),
		inlineText: { widthPx, heightPx, frame: { xPx: 0, yPx: 0, widthPx, heightPx }, blocks },
	};
}

/** Both tiers share Word's run resolver. Horizontal guides use the EQ overstrike layout. */
export function rubyObject(
	guide: RubyGuide,
	surroundingPt: number,
	adapt: (run: TextRun) => LayoutRun[],
	measurer: TextMeasurer,
): LayoutObject | undefined {
	const rows = rubyRuns(guide, surroundingPt);
	if (guide.alignment === 'rightVertical') {
		const [base, reading] = rows.operands;
		const vertical = verticalRubyObject(
			base.runs.flatMap(adapt),
			reading.runs.flatMap(adapt),
			surroundingPt,
			measurer,
		);
		if (vertical) return vertical;
	}
	return overstrikeObject(rows, adapt, measurer);
}
