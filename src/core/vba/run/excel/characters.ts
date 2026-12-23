import { parseArgbHex } from '../../../color/hex-rgb';
import { resolveColor } from '../../../xlsx/layout/colors';
import { cellFont, richRunFont } from '../../../xlsx/layout/style-view';
import type { Font, RichTextRun } from '../../../xlsx/model';
import type { ExcelCharactersExtras } from '../excel-extras';
import { numeric, colorKey } from '../excel-format-values';
import { fontPatch, readFont } from '../excel-font-values';
import { VbaHostError } from '../host-objects';
import { officeLong } from '../office';
import type { VbaWorksheetPort } from '../office-excel';
import type { VbaWireValue } from '../wire';

/**
 * Excel's longest cell text, and the runs one cell may carry: the collaboration codec drops all
 * the runs of a cell that has more than 1024.
 */
const MAX_TEXT = 32767;
const MAX_RUNS = 1024;

interface Segment {
	text: string;
	font: Font;
}

const fontKey = (font: Font) =>
	JSON.stringify(Object.entries(font).sort(([a], [b]) => (a < b ? -1 : 1)));

/** `change` over `font`, where a property set to undefined goes. */
function changed(font: Font, change: Partial<Font>): Font {
	const next = { ...font, ...change };
	for (const key of Object.keys(next) as (keyof Font)[])
		if (next[key] === undefined) delete next[key];
	return next;
}

/** The runs of a text cell with their fonts, or undefined for a cell with one font. */
function runsOf(sheet: VbaWorksheetPort, row: number, col: number): RichTextRun[] | undefined {
	const runs = sheet.richText?.(row, col)?.runs?.filter((run) => run.text);
	return runs?.length && sheet.cellStyle ? runs : undefined;
}

/** The characters a `Characters(Start, Length)` call names, as a half-open zero-based span. */
function span(args: readonly VbaWireValue[]): [number, number | undefined] {
	const arg = (value: VbaWireValue | undefined) =>
		!value || value.t === 'missing' || value.t === 'empty' ? undefined : Math.trunc(numeric(value));
	const start = arg(args[0]) ?? 1;
	const length = arg(args[1]);
	if (start < 0 || (length !== undefined && length < 0)) throw new VbaHostError(1004);
	// Excel counts a length of 0 as one character, and a start of 0 as the position before the text.
	return [start - 1, length === undefined ? undefined : start - 1 + Math.max(length, 1)];
}

export const charactersExtras: ExcelCharactersExtras = {
	classes: [
		{
			name: 'Characters',
			members: [
				{ name: 'Font', get: true },
				{ name: 'Text', get: true },
				{ name: 'Parent', get: true },
				{ name: 'Application', get: true },
			],
		},
	],
	runFonts(sheet, row, col) {
		const runs = runsOf(sheet, row, col);
		if (!runs) return undefined;
		const { style, defaultFont } = sheet.cellStyle!(row, col);
		const cell = cellFont(style.font, defaultFont);
		return runs.map((run) => richRunFont(run.font, cell, defaultFont));
	},
	setRunFonts(sheet, areas, change) {
		for (const { start, end } of areas)
			for (let row = start.row; row <= end.row; row++)
				for (let col = start.col; col <= end.col; col++) {
					const runs = runsOf(sheet, row, col);
					// A run without a font of its own follows the cell, which has the change already.
					if (!runs?.some((run) => run.font)) continue;
					if (!sheet.setRichText) throw new VbaHostError(438);
					const next = runs.map((run) =>
						run.font ? { ...run, font: changed(run.font, change) } : run,
					);
					sheet.setRichText(row, col, next);
				}
	},
	member: { name: 'Characters', get: true, params: ['Start', 'Length'] },
	create({ objects, sheet, areas, args, readOnly, application, parent }) {
		const first = areas[0];
		if (
			!first ||
			areas.length !== 1 ||
			first.start.row !== first.end.row ||
			first.start.col !== first.end.col
		)
			throw new VbaHostError(1004);
		const { row, col } = first.start;
		const [from, to] = span(args);
		if (!sheet.cellStyle) throw new VbaHostError(438);
		const state = () => {
			const { style, defaultFont, theme } = sheet.cellStyle!(row, col);
			const rich = sheet.richText?.(row, col);
			const cell = cellFont(style.font, defaultFont);
			const text = rich?.text ?? '';
			if (text.length > MAX_TEXT) throw new VbaHostError(1004);
			let end = Math.min(to ?? text.length, text.length);
			let start = Math.max(from, 0);
			// A run never splits a surrogate pair: a lone half does not survive the shared text
			// of a collaboration session, and the runs of the cell would be dropped with it.
			const low = (at: number) => (text.charCodeAt(at) & 0xfc00) === 0xdc00;
			const high = (at: number) => (text.charCodeAt(at) & 0xfc00) === 0xd800;
			if (start > 0 && start < text.length && low(start) && high(start - 1)) start--;
			if (end > 0 && end < text.length && low(end) && high(end - 1)) end++;
			return { rich, text, cell, defaultFont, theme, start, end: Math.max(end, start) };
		};
		const segments = (s: ReturnType<typeof state>): Segment[] => {
			if (!s.rich) return [];
			if (!s.rich.runs?.length) return [{ text: s.rich.text, font: s.cell }];
			return s.rich.runs.map((run) => ({
				text: run.text,
				font: richRunFont(run.font, s.cell, s.defaultFont),
			}));
		};
		const read = (field: string): VbaWireValue => {
			const s = state();
			let at = 0;
			const fonts: Font[] = [];
			for (const part of segments(s)) {
				if (at < s.end && at + part.text.length > s.start) fonts.push(part.font);
				at += part.text.length;
			}
			if (!fonts.length) fonts.push(s.cell);
			const key = (font: Font) =>
				field === 'Color'
					? colorKey(font.color)
					: String(readFont(font, s.defaultFont, s.theme, field));
			const head = fonts[0]!;
			if (fonts.some((font) => key(font) !== key(head))) return { t: 'null' };
			if (field === 'Color') {
				const rgb = parseArgbHex(resolveColor(head.color, s.theme) ?? '000000')!;
				return { t: 'double', v: rgb[0] | (rgb[1] << 8) | (rgb[2] << 16) };
			}
			const value = readFont(head, s.defaultFont, s.theme, field);
			if (typeof value === 'boolean') return { t: 'boolean', v: value };
			if (typeof value === 'string') return { t: 'string', v: value };
			return field === 'Underline' ? officeLong(value) : { t: 'double', v: value };
		};
		const write = (field: string, value: VbaWireValue) => {
			if (readOnly()) throw new VbaHostError(1004);
			const change = fontPatch(field, value);
			if (!change || !sheet.applyStyle) {
				if (!sheet.applyStyle) throw new VbaHostError(438);
				return;
			}
			const s = state();
			// A number, a formula or an empty cell has no characters of its own: Excel formats the cell.
			if (!s.rich || !sheet.setRichText) return sheet.applyStyle(first, { font: change });
			if (s.start >= s.end) return;
			const parts: Segment[] = [];
			let at = 0;
			for (const part of segments(s)) {
				const lo = Math.max(s.start - at, 0);
				const hi = Math.min(s.end - at, part.text.length);
				const cuts = lo < hi ? [0, lo, hi, part.text.length] : [0, part.text.length];
				for (let i = 0; i + 1 < cuts.length; i++) {
					const a = cuts[i]!;
					const b = cuts[i + 1]!;
					if (a === b) continue;
					const inside = lo < hi && a >= lo && b <= hi;
					const font = inside ? changed(part.font, change) : part.font;
					const last = parts.at(-1);
					if (last && fontKey(last.font) === fontKey(font)) last.text += part.text.slice(a, b);
					else parts.push({ text: part.text.slice(a, b), font });
				}
				at += part.text.length;
			}
			if (parts.length > MAX_RUNS) throw new VbaHostError(1004);
			const one = parts.length === 1 ? parts[0]! : undefined;
			const cellDelta = one && fontKey(one.font) !== fontKey(s.cell);
			const runs: RichTextRun[] | undefined = one
				? undefined
				: parts.map(({ text, font }) => ({ text, font }));
			if (!one && JSON.stringify(runs) === JSON.stringify(s.rich.runs)) return;
			if (one && !cellDelta && !s.rich.runs?.length) return;
			const apply = () => {
				if (cellDelta) {
					const font: Record<string, unknown> = {};
					for (const key of new Set([...Object.keys(one.font), ...Object.keys(s.cell)])) {
						const next = (one.font as Record<string, unknown>)[key];
						if (JSON.stringify(next) !== JSON.stringify((s.cell as Record<string, unknown>)[key]))
							font[key] = next;
					}
					sheet.applyStyle!(first, { font: font as Font });
				}
				if (runs || s.rich!.runs?.length) sheet.setRichText!(row, col, runs);
			};
			if (cellDelta && (runs || s.rich.runs?.length)) {
				if (!sheet.batch) throw new VbaHostError(438);
				sheet.batch(apply);
			} else apply();
		};
		const font = () =>
			objects.add('Font', {
				get: (key) =>
					key === 'Application' ? application() : key === 'Parent' ? parent() : read(key),
				let: (key, _args, value) => write(key, value),
			});
		return objects.add('Characters', {
			get: (key) => {
				if (key === 'Application') return application();
				if (key === 'Parent') return parent();
				if (key === 'Font') return font();
				const s = state();
				return { t: 'string', v: s.text.slice(s.start, s.end) };
			},
		});
	},
};
