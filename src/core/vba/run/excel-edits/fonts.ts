// The Font members a recorded macro writes besides the base host's seven, and all of them for whole
// rows and columns. Texts with several fonts keep them: each run takes the change.
import type { CellRange } from '../../../xlsx/address';
import type { Font, ThemePalette } from '../../../xlsx/model';
import { paletteIndex } from '../excel/interior';
import type { ExcelCharactersExtras } from '../excel-extras';
import { flag, fontMembers, fontPatch, UNSET } from '../excel-font-values';
import { numeric } from '../excel-format-values';
import { VbaHostError } from '../host-objects';
import { officeLong, officeText } from '../office';
import type { VbaWorksheetPort } from '../office-excel';
import type { VbaHostMember } from '../protocol';
import type { VbaWireValue } from '../wire';
import { boolean, code, double, NULL, text, unsupported } from './arguments';
import {
	bounded,
	cellOf,
	fail,
	formatEach,
	isLarge,
	open,
	together,
	TOO_LARGE,
	visited,
} from './edit';
import { agreed } from './formats';
import { properties, type Member, type Members } from './members';

const MAX_RICH = 4096;
type Change = (font: Font, theme: ThemePalette) => Partial<Font> | undefined;

export const fontConstants = { xlThemeFontNone: 0, xlThemeFontMajor: 1, xlThemeFontMinor: 2 };

export const fontExtraMembers: VbaHostMember[] = properties(
	'ThemeColor TintAndShade ColorIndex FontStyle ThemeFont Superscript Subscript OutlineFont Shadow',
);

/** The file's index of an XlThemeColor, which counts from 1. */
export function themeIndex(value: VbaWireValue): number {
	const index = code(value);
	if (index < 1 || index > 12) throw new VbaHostError(1004);
	return index - 1;
}

export function tintOf(value: VbaWireValue): number {
	const tint = numeric(value);
	if (!(tint >= -1 && tint <= 1)) throw new VbaHostError(1004);
	return tint;
}

function styleName(font: Font): string {
	if (font.bold) return font.italic ? 'Bold Italic' : 'Bold';
	return font.italic ? 'Italic' : 'Regular';
}

const changes: Record<string, (value: VbaWireValue) => Change> = {
	ThemeColor: (value) => {
		const theme = themeIndex(value);
		return () => ({ color: { theme } });
	},
	TintAndShade: (value) => {
		const tint = tintOf(value);
		return ({ color = { auto: true } }) =>
			tint === (color.tint ?? 0) ? undefined : { color: { ...color, tint } };
	},
	ColorIndex: (value) => {
		const index = code(value);
		if (index === -4142) return () => undefined;
		if (index === 0 || index === -4105) return () => ({ color: { auto: true } });
		if (index < 1 || index > 56) throw new VbaHostError(1004);
		return () => ({ color: { indexed: index + 7 } });
	},
	FontStyle: (value) => {
		const name = text(value).toLowerCase();
		return () => ({
			bold: /\bbold\b/.test(name) || UNSET,
			italic: /\bitalic\b/.test(name) || UNSET,
		});
	},
	ThemeFont: (value) => {
		const index = code(value);
		if (index < 0 || index > 2) throw new VbaHostError(1004);
		return (_font, theme) =>
			index === 0
				? { scheme: UNSET }
				: index === 1
					? { scheme: 'major', name: theme.majorFont }
					: { scheme: 'minor', name: theme.minorFont };
	},
	...Object.fromEntries(
		(['superscript', 'subscript'] as const).map((kind) => [
			kind === 'superscript' ? 'Superscript' : 'Subscript',
			(value: VbaWireValue): Change => {
				const on = flag(value);
				return ({ vertAlign }) =>
					on ? { vertAlign: kind } : vertAlign === kind ? { vertAlign: UNSET } : undefined;
			},
		]),
	),
};

const reads: Record<string, (font: Font, theme: ThemePalette) => string | number | boolean> = {
	// -1 stands for a color of no theme, which Excel reads as Null.
	ThemeColor: ({ color }) => (color?.theme === undefined ? -1 : color.theme + 1),
	TintAndShade: ({ color }) => color?.tint ?? 0,
	ColorIndex: ({ color }, theme) => paletteIndex(color ?? { auto: true }, theme),
	FontStyle: styleName,
	ThemeFont: ({ scheme }) => (scheme === 'major' ? 1 : scheme === 'minor' ? 2 : 0),
	Superscript: ({ vertAlign }) => vertAlign === 'superscript',
	Subscript: ({ vertAlign }) => vertAlign === 'subscript',
};

export function fonts(
	sheet: VbaWorksheetPort,
	areas: readonly CellRange[],
	characters: ExcelCharactersExtras | undefined,
): Members {
	const read = (name: string): VbaWireValue => {
		let mixed = false;
		const value = agreed(sheet, areas, ({ style, theme }, row, col) => {
			const [first = style.font, ...others] = characters?.runFonts(sheet, row, col) ?? [];
			const own = reads[name]!(first, theme);
			if (others.some((font) => reads[name]!(font, theme) !== own)) mixed = true;
			return own;
		});
		if (mixed || value === undefined || (name === 'ThemeColor' && value === -1)) return NULL;
		if (typeof value === 'string') return officeText(value);
		if (typeof value === 'boolean') return boolean(value);
		return name === 'TintAndShade' ? double(value) : officeLong(value);
	};
	const write = (change: Change) => {
		const edit = open(sheet);
		bounded(edit, areas);
		const { theme } = edit.book;
		const rich: { area: CellRange; font: Partial<Font> }[] = [];
		for (const area of characters ? areas : []) {
			const part = visited(edit, area);
			if (!part) continue;
			for (const [row, cells] of edit.sheet.rows) {
				if (row < part.start.row || row > part.end.row) continue;
				for (const [col, cell] of cells) {
					if (!cell.richText || col < part.start.col || col > part.end.col) continue;
					if (rich.length >= MAX_RICH) throw fail(TOO_LARGE);
					const patches = characters!.runFonts(sheet, row, col)?.map((font) => change(font, theme));
					if (!patches) continue;
					const keys = new Set(patches.map((patch) => JSON.stringify(patch ?? null)));
					if (keys.size > 1)
						throw unsupported('This Font property for text with several fonts in one cell');
					if (patches[0]) rich.push({ area: cellOf(row, col), font: patches[0] });
				}
			}
		}
		const apply = () =>
			formatEach(edit, areas, ({ font }) => {
				const next = change(font, theme);
				return next && { font: next };
			});
		if (!rich.length) return apply();
		together(edit, () => {
			apply();
			for (const { area, font } of rich) characters!.setRunFonts(sheet, [area], font);
		});
	};
	const effect = (name: string): Member => ({
		get: () => boolean(false),
		// The recorder writes both as False with every font.
		let(value) {
			if (flag(value)) throw unsupported(`Font.${name} = True`);
		},
	});
	const members: Record<string, Member> = {
		OutlineFont: effect('OutlineFont'),
		Shadow: effect('Shadow'),
	};
	for (const name of Object.keys(changes))
		members[name] = { get: () => read(name), let: (value) => write(changes[name]!(value)) };
	for (const name of fontMembers)
		members[name] = {
			let(value, _args, base) {
				if (!isLarge(open(sheet), areas)) return base();
				const font = fontPatch(name, value);
				if (font) write(() => font);
			},
		};
	return members;
}
