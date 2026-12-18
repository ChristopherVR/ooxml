import { parseArgbHex } from '../../../color/hex-rgb';
import { INDEXED_COLORS, resolveColor } from '../../../xlsx/layout/colors';
import type { Color, Fill, PatternType, ThemePalette } from '../../../xlsx/model';
import { color, colorKey, numeric } from '../excel-format-values';
import { VbaHostError } from '../host-objects';
import type { VbaWireValue } from '../wire';

export const interiorMembers = [
	'Color',
	'ColorIndex',
	'Pattern',
	'PatternColor',
	'PatternColorIndex',
	'PatternThemeColor',
	'PatternTintAndShade',
	'ThemeColor',
	'TintAndShade',
];

const AUTOMATIC = -4105;
const NONE = -4142;
const LINEAR = 4000;
const RECTANGULAR = 4001;
type Pattern = Extract<Fill, { type: 'pattern' }>;
type Slot = 'color' | 'pattern';

// xlPattern constants, as the name after `xlPattern`, the value and the pattern a workbook Excel
// wrote saves it as.
const patterns: [string, number, PatternType][] = [
	['Solid', 1, 'solid'],
	['Gray75', -4126, 'darkGray'],
	['Gray50', -4125, 'mediumGray'],
	['Gray25', -4124, 'lightGray'],
	['Gray16', 17, 'gray125'],
	['Gray8', 18, 'gray0625'],
	['Horizontal', -4128, 'darkHorizontal'],
	['Vertical', -4166, 'darkVertical'],
	['Down', -4121, 'darkDown'],
	['Up', -4162, 'darkUp'],
	['Checker', 9, 'darkGrid'],
	['SemiGray75', 10, 'darkTrellis'],
	['LightHorizontal', 11, 'lightHorizontal'],
	['LightVertical', 12, 'lightVertical'],
	['LightDown', 13, 'lightDown'],
	['LightUp', 14, 'lightUp'],
	['Grid', 15, 'lightGrid'],
	['CrissCross', 16, 'lightTrellis'],
];
const patternCodes = new Map(patterns.map(([, code, name]) => [code, name]));
const codeOf = new Map(patterns.map(([, code, name]) => [name, code]));
const themeNames =
	'Dark1 Light1 Dark2 Light2 Accent1 Accent2 Accent3 Accent4 Accent5 Accent6 Hyperlink FollowedHyperlink'.split(
		' ',
	);

/** XlPattern, XlColorIndex and XlThemeColor, by their documented names. */
export const interiorConstants = {
	...Object.fromEntries(patterns.map(([name, code]) => ['xlPattern' + name, code])),
	xlPatternAutomatic: AUTOMATIC,
	xlPatternNone: NONE,
	xlPatternLinearGradient: LINEAR,
	xlPatternRectangularGradient: RECTANGULAR,
	xlColorIndexAutomatic: AUTOMATIC,
	xlColorIndexNone: NONE,
	...Object.fromEntries(themeNames.map((name, i) => ['xlThemeColor' + name, i + 1])),
};
// Excel's xlThemeColor order against the theme slots of a workbook: dark1, light1, dark2, light2.
const themeSlots = [1, 0, 3, 2, 4, 5, 6, 7, 8, 9, 10, 11];

/** Which of a fill's two colors is `Color` and which is `PatternColor`: they swap for a solid fill. */
function pick(fill: Pattern, slot: Slot): Color | undefined {
	if (fill.pattern === 'none') return undefined;
	if (fill.pattern === 'solid')
		return slot === 'color' ? (fill.fgColor ?? fill.bgColor) : fill.bgColor;
	return slot === 'color' ? fill.bgColor : fill.fgColor;
}

function toPattern(fill: Fill): Pattern {
	if (fill.type !== 'pattern') throw new VbaHostError(1004);
	return fill;
}

/** A color written over a gradient replaces it, as over an empty cell (Excel, through COM). */
const plain = (fill: Fill): Pattern =>
	fill.type === 'gradient' ? { type: 'pattern', pattern: 'none' } : fill;

function paletteIndex(source: Color | undefined, theme: ThemePalette): number {
	if (source?.auto || source?.indexed === 64) return AUTOMATIC;
	if (source?.indexed !== undefined && source.indexed >= 8 && source.indexed <= 63 && !source.tint)
		return source.indexed - 7;
	const rgb = parseArgbHex(resolveColor(source, theme, '000000')!)!;
	let best = 1;
	let nearest = Infinity;
	for (let n = 1; n <= 56; n++) {
		const [r, g, b] = parseArgbHex(INDEXED_COLORS[n + 7]!)!;
		const distance = (r - rgb[0]) ** 2 + (g - rgb[1]) ** 2 + (b - rgb[2]) ** 2;
		if (distance < nearest) [best, nearest] = [n, distance];
	}
	return best;
}

/** The value of one Interior property, and what makes two cells differ in it. */
export function readInterior(
	field: string,
	fill: Fill,
	theme: ThemePalette,
): { key: string | number; value: number } {
	if (field === 'Pattern') {
		const code =
			fill.type === 'gradient'
				? fill.gradient === 'path'
					? RECTANGULAR
					: LINEAR
				: fill.pattern === 'none'
					? NONE
					: (codeOf.get(fill.pattern) ?? 1);
		return { key: code, value: code };
	}
	const slot: Slot = field.startsWith('Pattern') ? 'pattern' : 'color';
	const plain = toPattern(fill);
	const source = pick(plain, slot);
	if (field === 'Color' || field === 'PatternColor') {
		const rgb = parseArgbHex(
			resolveColor(source, theme) ?? (slot === 'color' ? 'FFFFFF' : '000000'),
		)!;
		return { key: colorKey(source), value: rgb[0] | (rgb[1] << 8) | (rgb[2] << 16) };
	}
	let value: number;
	if (field.endsWith('ColorIndex'))
		value = plain.pattern === 'none' ? NONE : paletteIndex(source, theme);
	else if (field.endsWith('ThemeColor'))
		value = source?.theme === undefined ? 0 : themeSlots.indexOf(source.theme) + 1;
	else value = source?.tint ?? 0;
	return { key: value, value };
}

function bounded(value: number, low: number, high: number): number {
	if (!(value >= low && value <= high)) throw new VbaHostError(1004);
	return value;
}

/** Returns what each cell's fill becomes. Validates the value once, before any cell changes. */
export function interiorWriter(field: string, value: VbaWireValue): (fill: Fill) => Fill {
	if (field === 'Pattern') return setPattern(Math.trunc(numeric(value)));
	const slot: Slot = field.startsWith('Pattern') ? 'pattern' : 'color';
	const solidDefault = (fill: Pattern) =>
		slot === 'color' && (fill.pattern === 'solid' || fill.pattern === 'none') ? 65 : 64;
	if (field === 'Color' || field === 'PatternColor') {
		const set = color(value, false);
		return (fill) => setSlot(fill, slot, set);
	}
	if (field.endsWith('ColorIndex')) {
		const index = Math.trunc(numeric(value));
		if (index === NONE && slot === 'color') return () => ({ type: 'pattern', pattern: 'none' });
		if (index !== AUTOMATIC) bounded(index, 1, 56);
		return (fill) =>
			setSlot(fill, slot, {
				indexed: index === AUTOMATIC ? solidDefault(plain(fill)) : index + 7,
			});
	}
	if (field.endsWith('ThemeColor')) {
		const theme = themeSlots[bounded(Math.trunc(numeric(value)), 1, 12) - 1]!;
		return (fill) => setSlot(fill, slot, { theme });
	}
	const tint = bounded(numeric(value), -1, 1);
	return (fill) => {
		// A tint changes no gradient: Excel leaves it as it is.
		if (fill.type === 'gradient') return fill;
		const current = fill;
		const { tint: _old, ...base } = pick(current, slot) ?? { indexed: solidDefault(current) };
		return setSlot(current, slot, tint === 0 ? base : { ...base, tint });
	};
}

function setSlot(source: Fill, slot: Slot, set: Color): Fill {
	const fill = plain(source);
	if (fill.pattern === 'none' || fill.pattern === 'solid') {
		// A plain fill takes Color as its foreground and PatternColor as the (hidden) background.
		return slot === 'color'
			? {
					type: 'pattern',
					pattern: 'solid',
					fgColor: set,
					bgColor: fill.bgColor ?? { indexed: 64 },
				}
			: {
					type: 'pattern',
					pattern: 'solid',
					fgColor: fill.fgColor ?? { indexed: 65 },
					bgColor: set,
				};
	}
	return slot === 'color' ? { ...fill, bgColor: set } : { ...fill, fgColor: set };
}

function setPattern(code: number): (fill: Fill) => Fill {
	if (code === NONE) return () => ({ type: 'pattern', pattern: 'none' });
	if (code === LINEAR || code === RECTANGULAR)
		throw new VbaHostError(1004, 'Gradient fills are not supported');
	const pattern = code === AUTOMATIC ? 'solid' : patternCodes.get(code);
	if (!pattern) throw new VbaHostError(1004);
	return (source) => {
		const was = source.type === 'pattern' ? source : undefined;
		if (!was || was.pattern === 'none')
			return pattern === 'solid'
				? { type: 'pattern', pattern, fgColor: { indexed: 65 }, bgColor: { indexed: 64 } }
				: { type: 'pattern', pattern };
		if ((was.pattern === 'solid') === (pattern === 'solid')) return { ...was, pattern };
		// Color and PatternColor keep their meaning, so a solid fill and a pattern swap their fields.
		const next: Pattern = { type: 'pattern', pattern };
		const keep = (c: Color | undefined) => (c && c.indexed !== 64 ? c : undefined);
		const fg = pattern === 'solid' ? (keep(was.bgColor) ?? { indexed: 65 }) : keep(was.bgColor);
		const bg = keep(was.fgColor) ?? (pattern === 'solid' ? { indexed: 64 } : undefined);
		if (fg) next.fgColor = fg;
		if (bg) next.bgColor = bg;
		return next;
	};
}
