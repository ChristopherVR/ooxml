/**
 * What the theme of a drawing gives the paint of one shape, as Visio 16 resolves it: the formats
 * its Quick Style matrices select in the effect or connector scheme, against the colours its Quick
 * Style colour indices select in the colour scheme. Measured cell by cell against generated themes
 * (`theme-paint-native.test.ts`); MS-VSDX 2.2.7.4 names the parts but not these rules.
 * https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-vsdx/cd5bb66b-7f2f-49b5-a630-9ae976bbdb26
 */
import { resolveDrawingColor } from '../drawingml/index';
import { hexToRgbChannels } from '../color/color-primitives';
import { sectionRows, type Cells } from './sheet';
import {
	colorChoice,
	drawingPaint,
	integer,
	perFormat,
	themeChild,
	THEME_NS,
	type ThemeColorSource,
} from './theme-color';
import { defaultFormat } from './theme-default';
import { themeGradient, type ThemeGradient } from './theme-gradient';
import {
	FIRST_CUSTOM_SCHEME,
	themeBaseColor,
	themeSelection,
	type ThemeResources,
} from './theme-resolve';

/** A colour is undefined when its definition is not understood; the rest still holds. */
export interface ThemeFill {
	color: string | undefined;
	background: string | undefined;
	transparency: number;
	backgroundTransparency: number;
	pattern: number;
	/** Null for a gradient that uses something that is not understood. */
	gradient?: ThemeGradient | null;
	/** Visio takes the background from its built-in copy of the theme; the part does not say it. */
	guessedBackground?: true;
}
export interface ThemeLine {
	color: string | undefined;
	transparency: number;
	/** Inches; undefined when the theme's own width is malformed. */
	weight: number | undefined;
	/** LineCap, undefined for an unknown token. */
	cap: number | undefined;
	pattern: number;
	rounding: number;
	arrows: { begin: number; beginSize: number; end: number; endSize: number };
	gradient?: ThemeGradient | null;
}
export interface ThemeFont {
	color: string | undefined;
	/** The bold, italic and underline bits of the Style cell. */
	style: number;
}
/** `root`: the shape shows what the root style saves, colours included. */
export interface ThemePaint {
	fill?: ThemeFill | 'root';
	line?: ThemeLine | 'root';
	font?: ThemeFont | 'root';
}

const EMU = 914_400;
/** The width of a theme line that names none, in EMU: 0.75 point. */
const DEFAULT_WIDTH = 9525;

/** What a format does not say is the root style's; `fallback` is what Visio saves there. */
function rootNumber(cells: Cells | undefined, name: string, fallback: number): number {
	const value = Number(cells?.get(name)?.value || NaN);
	return Number.isFinite(value) ? value : fallback;
}
/**
 * LineCap by DrawingML token. Office's omitted cap is flat (MS-OI29500 2.1.1212), despite the
 * ECMA prose saying square:
 * https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/5564035f-88ff-4ab8-bbfb-d2998a83324d
 */
const CAPS: Readonly<Record<string, number>> = { rnd: 0, flat: 1, sq: 2 };

/** The background of a fill that is no pattern: its Quick Style colour, 30% lighter. */
const lighter = (color: string | undefined): string | undefined =>
	color &&
	resolveDrawingColor(
		{
			kind: 'srgb',
			value: color.slice(1),
			transforms: [{ name: 'lumOff', value: '30000' }],
		},
		undefined,
		{ transformOrder: 'document' },
	)?.hex.toLowerCase();

/** What a fill format says of itself, for one base colour. */
const fillFormat = perFormat((format, colors, base): Partial<ThemeFill> => {
	const kind = format.localName;
	if (kind === 'noFill') return {};
	if (kind === 'solidFill') {
		const paint = drawingPaint(colorChoice(format), colors, base);
		const transparency = paint ? 1 - paint.opacity : 0;
		return { color: paint?.color, transparency, backgroundTransparency: transparency };
	}
	if (kind === 'pattFill') {
		const part = (name: string) =>
			drawingPaint(colorChoice(themeChild(format, name)), colors, base)?.color;
		return { color: part('fgClr'), background: part('bgClr') };
	}
	if (kind !== 'gradFill') return { color: undefined };
	return { gradient: themeGradient(format, colors, base) ?? null };
});

function themeFill(cells: Cells, resources: ThemeResources): ThemePaint['fill'] {
	const selection = themeSelection(cells, 'Fill', resources);
	if (!selection || selection.kind === 'root') return selection?.kind;
	const { colors, base } = themeBaseColor(cells, 'Fill', resources);
	const root = resources.rootSheet?.cells;
	const plain = {
		color: base,
		background: lighter(base),
		transparency: rootNumber(root, 'FillForegndTrans', 0),
		backgroundTransparency: rootNumber(root, 'FillBkgndTrans', 0),
		pattern: rootNumber(root, 'FillPattern', 1),
	};
	const { connector, matrix } = selection;
	if (selection.kind === 'default')
		return { ...plain, ...defaultFormat(connector, matrix).fill(base, light(colors)) };
	const { format, theme } = selection;
	if (!format) return plain;
	const kind = format.localName;
	const pattern = connector
		? kind === 'pattFill'
			? 2
			: kind === 'noFill'
				? 0
				: 1
		: (theme.fillPatterns[matrix - 1] ?? 1);
	const own = (connector ? theme.connectorId : theme.effectId)! < FIRST_CUSTOM_SCHEME;
	return {
		...plain,
		...fillFormat(format, colors, base),
		pattern,
		...(own && kind !== 'pattFill' ? { guessedBackground: true } : {}),
	};
}

/** What a line format says of itself, for one base colour. */
const lineFormat = perFormat((format, colors, base): Partial<ThemeLine> => {
	if (themeChild(format, 'noFill')) return {};
	const width = format.getAttribute('w') ?? String(DEFAULT_WIDTH);
	const emu = /^\d{1,8}$/.test(width) ? Number(width) : Infinity;
	const cap = format.getAttribute('cap') ?? 'flat';
	const line = {
		weight: emu <= 20_116_800 ? emu / EMU : undefined,
		cap: Object.hasOwn(CAPS, cap) ? CAPS[cap] : undefined,
	};
	const solid = themeChild(format, 'solidFill');
	if (solid) {
		const paint = drawingPaint(colorChoice(solid), colors, base);
		return { ...line, color: paint?.color, transparency: paint ? 1 - paint.opacity : 0 };
	}
	const graded = themeChild(format, 'gradFill');
	return graded ? { ...line, gradient: themeGradient(graded, colors, base) ?? null } : line;
});

function themeLine(cells: Cells, resources: ThemeResources): ThemePaint['line'] {
	const selection = themeSelection(cells, 'Line', resources);
	if (!selection || selection.kind === 'root') return selection?.kind;
	const { colors, base } = themeBaseColor(cells, 'Line', resources);
	const root = resources.rootSheet?.cells;
	const line: ThemeLine = {
		color: base,
		transparency: rootNumber(root, 'LineColorTrans', 0),
		weight: rootNumber(root, 'LineWeight', DEFAULT_WIDTH / EMU),
		cap: rootNumber(root, 'LineCap', 0),
		pattern: rootNumber(root, 'LinePattern', 1),
		rounding: rootNumber(root, 'Rounding', 0),
		arrows: { begin: 0, beginSize: 2, end: 0, endSize: 2 },
	};
	const { connector, matrix } = selection;
	if (selection.kind === 'default') {
		const format = defaultFormat(connector, matrix);
		return { ...line, color: format.line(base), weight: format.weight, cap: CAPS['flat'] };
	}
	const { format, ends, theme } = selection;
	if (!format) return line;
	// The list has an entry for matrix 0 as well.
	const more = (connector ? theme.connectorLineStyles : theme.lineStyles)[matrix];
	return {
		...line,
		...(more ? { pattern: more.pattern, rounding: more.rounding / EMU } : {}),
		...(ends && more ? { arrows: more.arrows } : {}),
		...lineFormat(format, colors, base),
	};
}

const fontFormat = perFormat((format, colors, base): ThemeFont => ({
	color: drawingPaint(colorChoice(themeChild(format, 'color', THEME_NS)), colors, base)?.color,
	style: integer(format.getAttribute('style')) ?? 0,
}));

function themeFont(cells: Cells, resources: ThemeResources): ThemePaint['font'] {
	const selection = themeSelection(cells, 'Font', resources);
	if (!selection || selection.kind === 'root') return selection?.kind;
	const { colors, base } = themeBaseColor(cells, 'Font', resources);
	if (selection.kind === 'theme' && selection.format)
		return fontFormat(selection.format, colors, base);
	const row = resources.rootSheet && sectionRows(resources.rootSheet, 'Character')[0];
	const style = rootNumber(row?.cells, 'Style', 0);
	if (selection.kind === 'theme') return { color: base, style };
	const { connector, matrix } = selection;
	return { color: defaultFormat(connector, matrix).font(base, light(colors)), style };
}

/** The lightness of a colour on the 0-240 scale of the Windows colour dialog. */
function lightness(color: string): number {
	const rgb = hexToRgbChannels(color);
	if (!rgb) return 0;
	const sum = Math.max(rgb.r, rgb.g, rgb.b) + Math.min(rgb.r, rgb.g, rgb.b);
	return Math.floor((sum * 240 + 255) / 510);
}
/** A colour that hardly shows on the theme's background gives way to the one that shows best. */
function visible(color: string, others: readonly (string | undefined)[], background: string) {
	const ground = lightness(background);
	const contrast = (value: string) => Math.abs(lightness(value) - ground);
	let best = color;
	if (contrast(color) < 40)
		for (const other of others) if (other && contrast(other) > contrast(best)) best = other;
	return best;
}
const light = (colors: ReadonlyMap<string, ThemeColorSource>) =>
	drawingPaint(colors.get('lt1'), colors)?.color;
function backgroundOf(cells: Cells, resources: ThemeResources): string | undefined {
	const { colors } = themeBaseColor(cells, 'Fill', resources);
	return drawingPaint(colors.get('bkgnd'), colors)?.color ?? light(colors);
}

/**
 * Resolve only saved theme selectors, never ShapeSheet formula text. A part is undefined when no
 * theme applies to it. QuickStyleVariation bits 8 (fill), 4 (line) and 2 (text) keep that colour
 * apart from the background; they compare the theme's own colours, never those the shape overrides
 * or the root style gives.
 */
export function themePaint(cells: Cells, resources: ThemeResources): ThemePaint {
	const fill = themeFill(cells, resources),
		line = themeLine(cells, resources),
		font = themeFont(cells, resources);
	const variation = integer(cells.get('QuickStyleVariation')?.value) ?? 0;
	const background = variation & 14 ? backgroundOf(cells, resources) : undefined;
	const vary = <T extends { color: string | undefined }>(
		part: T | 'root' | undefined,
		bit: number,
		others: readonly (string | undefined)[],
	): T | 'root' | undefined =>
		part && part !== 'root' && part.color && background && variation & bit
			? { ...part, color: visible(part.color, others, background) }
			: part;
	const own = (part: { color: string | undefined } | 'root' | undefined) =>
		part && part !== 'root' ? part.color : undefined;
	const varied = {
		fill: vary(fill, 8, [own(line)]),
		line: vary(line, 4, [own(fill), '#ffffff']),
		font: vary(font, 2, [own(fill), own(line), '#ffffff']),
	};
	return {
		...(varied.fill ? { fill: varied.fill } : {}),
		...(varied.line ? { line: varied.line } : {}),
		...(varied.font ? { font: varied.font } : {}),
	};
}
