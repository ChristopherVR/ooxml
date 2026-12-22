import type { TextRun } from '../model';
import { isRunHiddenForReview, type ReviewDisplayMode } from '../review-formatting-display';
import type { LayoutObject, LayoutRun } from './input';
import { legacyEqMath } from './legacy-eq-math';
import type { TextMeasurer } from './measure';
import { layoutParagraph } from './paragraph-layout';
import type { LayoutParagraphBox } from './result';
import { graphemesOf } from './text-breaks';
import { ptToPx } from './units';

interface Operand<T = TextRun> {
	offsetPt: number;
	runs: T[];
}

interface Overstrike<T = TextRun> {
	align: 'l' | 'c' | 'r';
	distribution?: 'distributeLetter' | 'distributeSpace';
	operands: readonly Operand<T>[];
}

type EqDisplay = Overstrike | { math: TextRun };

function parseDisplay(codes: TextRun[]): EqDisplay | undefined {
	const code = codes.map((item) => item.fieldCode).join('');
	const overstrike = parseOverstrike(code, codes);
	if (overstrike) return overstrike;
	const omml = legacyEqMath(code, codes);
	if (!omml) return undefined;
	// Use the instruction's size and ink. Display style keeps a fraction's operands
	// at full size without changing the alignment of the containing paragraph.
	const { fieldCode: _code, ...style } = codes[0]!;
	return { math: { ...style, equation: { omml, display: true } } };
}

/** EQ display-only fields store their output as formatted instruction runs. */
export function legacyEqFields(
	runs: TextRun[],
	reviewMode: ReviewDisplayMode = 'all',
): Map<TextRun, EqDisplay> {
	const fields = new Map<TextRun, EqDisplay>();
	let depth = 0;
	let begin: TextRun | undefined;
	let codes: TextRun[] = [];
	for (const [index, run] of runs.entries()) {
		if (run.fieldChar === 'begin') {
			depth++;
			begin = depth === 1 ? run : undefined;
			codes = [];
		} else if (run.fieldChar === 'end') {
			if (begin && depth === 1 && codes.length) {
				const display = parseDisplay(codes);
				if (display) fields.set(begin, display);
			}
			depth = Math.max(0, depth - 1);
			begin = undefined;
		} else if (begin) {
			// Empty results may still include a separator. Never double-paint a saved result.
			if (run.fieldChar === 'separate' && runs[index + 1]?.fieldChar === 'end') continue;
			if (run.fieldCode === undefined) begin = undefined;
			else if (!isRunHiddenForReview(run, reviewMode)) codes.push(run);
		}
	}
	return fields;
}

/** Overstruck plain text and raised/lowered text, with Word's escaped punctuation. */
function parseOverstrike(code: string, runs: TextRun[]): Overstrike | undefined {
	const opening = /^\s*EQ\s+\\o\s*(?:\\a([lcr])\s*)?\(/iu.exec(code);
	if (!opening) return undefined;
	const align = opening[1]?.toLowerCase();
	let position = opening[0].length;
	const operands: Operand[] = [];
	// Blanks are skipped by hand and no two blank runs can split the same text, so each
	// match is linear in the instruction length.
	const shifted = /\\s\s*\\(up|do)(?:\s*(\d{1,3}))?\s*\(/iuy;
	const literal = /(?:\\[(),;\\]|[^\\(),;])+/uy;
	let index = 0;
	let runStart = 0;
	for (;;) {
		shifted.lastIndex = skipBlanks(code, position);
		const shift = shifted.exec(code);
		const distance = shift ? Number(shift[2] ?? 2) : 0;
		if (distance > 127) return undefined;
		const offsetPt = shift?.[1]?.toLowerCase() === 'do' ? -distance : distance;
		if (shift) position = shifted.lastIndex;
		literal.lastIndex = position;
		if (!literal.test(code)) return undefined;
		const end = literal.lastIndex;
		const pieces: TextRun[] = [];
		const escapes = [...code.slice(position, end).matchAll(/\\[(),;\\]/gu)].map(
			(match) => position + match.index,
		);
		let escapeIndex = 0;
		// Assign each piece the formatting from the instruction characters that produced it.
		while (position < end && index < runs.length) {
			const run = runs[index]!;
			const runEnd = runStart + (run.fieldCode?.length ?? 0);
			if (position >= runEnd) {
				index++;
				runStart = runEnd;
				continue;
			}
			const boundary = Math.min(end, runEnd);
			const chunks: string[] = [];
			let escaped = escapes[escapeIndex] ?? end;
			while (escaped < boundary) {
				chunks.push(code.slice(position, escaped));
				position = escaped + 1;
				escaped = escapes[++escapeIndex] ?? end;
			}
			chunks.push(code.slice(position, boundary));
			const text = chunks.join('');
			if (text) {
				const { fieldCode: _code, ...style } = run;
				pieces.push({ ...style, text });
			}
			position = boundary;
		}
		operands.push({ offsetPt, runs: pieces });
		if (shift && code[position++] !== ')') return undefined;
		position = skipBlanks(code, position);
		const separator = code[position++];
		if (separator === ')') break;
		if (separator !== ',' && separator !== ';') return undefined;
	}
	if (code.slice(position).trim()) return undefined;
	return { align: align === 'l' || align === 'r' ? align : 'c', operands };
}

function skipBlanks(code: string, position: number): number {
	while (code[position] === ' ' || code[position] === '\t') position++;
	return position;
}

/** A single unwrapped line in an equation or a phonetic guide. */
export function inlineTextLine(id: string, runs: LayoutRun[], measurer: TextMeasurer) {
	const input = {
		kind: 'paragraph' as const,
		id,
		runs,
		ideographicSpaceIsPadding: true as const,
	};
	const { lines } = layoutParagraph(input, Number.MAX_SAFE_INTEGER, measurer, () => {});
	const line = lines[0];
	if (!line || lines.length !== 1) return undefined;
	const widthPx = line.fragments.reduce(
		(width, part) => Math.max(width, part.xPx + part.widthPx),
		0,
	);
	return { line, widthPx };
}

export function overstrikeObject<T>(
	field: Overstrike<T>,
	adapt: (run: T) => LayoutRun[],
	measurer: TextMeasurer,
): LayoutObject | undefined {
	const fieldMeasurer: TextMeasurer = {
		...measurer,
		// An ideographic space in an EQ character box occupies a full em even when the
		// resolved font does not have that glyph.
		widthOf: (text, font) =>
			text
				.split('\u3000')
				.reduce(
					(width, part, index) => width + measurer.widthOf(part, font) + (index ? font.sizePx : 0),
					0,
				),
	};
	const rows = field.operands.flatMap(({ offsetPt, runs }, index) => {
		const id = 'eq-' + index;
		const adapted = runs.flatMap(adapt);
		const row = inlineTextLine(id, adapted, fieldMeasurer);
		if (!row) return [];
		const above = (row.line.baselinePx ?? row.line.heightPx) + ptToPx(offsetPt);
		return [{ id, ...row, adapted, above }];
	});
	if (rows.length !== field.operands.length) return undefined;
	let widthPx = 0;
	let ascentPx = 0;
	let descentPx = 0;
	for (const row of rows) {
		widthPx = Math.max(widthPx, row.widthPx);
		ascentPx = Math.max(ascentPx, row.above);
		descentPx = Math.max(descentPx, row.line.heightPx - row.above);
	}
	const heightPx = ascentPx + descentPx;
	if (!(widthPx > 0) || !(heightPx > 0)) return undefined;
	// Word expands the narrower ruby tier. Letter distribution touches both
	// edges, space distribution leaves half a gap at each end. A lone glyph centers.
	if (field.distribution) {
		const inset = field.distribution === 'distributeSpace' ? 0.5 : 0;
		for (const row of rows) {
			if (row.widthPx >= widthPx) continue;
			const glyphs = row.adapted.flatMap((run) =>
				graphemesOf(run.text).map((text) => ({ ...run, text, sourceLength: text.length })),
			);
			if (glyphs.length < 2) continue;
			const split = inlineTextLine(row.id, glyphs, fieldMeasurer);
			if (!split || split.widthPx > widthPx) continue;
			const parts = split.line.fragments;
			if (parts.length < 2) continue;
			const gap = (widthPx - split.widthPx) / (parts.length - 1 + 2 * inset);
			for (const [index, part] of parts.entries()) part.xPx += (index + inset) * gap;
			row.line.fragments = parts;
			row.widthPx = widthPx;
		}
	}
	const blocks = rows.map<LayoutParagraphBox>(({ id, line, above, widthPx: width }) => ({
		kind: 'paragraph',
		blockId: id,
		xPx: field.align === 'l' ? 0 : (widthPx - width) / (field.align === 'r' ? 1 : 2),
		yPx: ascentPx - above,
		heightPx: line.heightPx,
		lines: [line],
	}));
	return {
		partName: '',
		contentType: '',
		widthPx,
		heightPx,
		descentPx,
		inlineText: { widthPx, heightPx, frame: { xPx: 0, yPx: 0, widthPx, heightPx }, blocks },
	};
}
