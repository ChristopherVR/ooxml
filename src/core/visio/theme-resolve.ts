/**
 * MS-VSDX ColorSchemeIndex (2.4.4.58), QuickStyleFillColor (2.4.4.270),
 * QuickStyleFillMatrix (2.4.4.271), and QuickStyleType (2.4.4.277):
 * https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-vsdx/1e7e9b7e-d116-41c0-9c53-5e57c26042a4
 * https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-vsdx/723529ce-4ac3-416d-b7be-362aa28be341
 * https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-vsdx/25689058-b1e7-4d3c-a833-0a4c7180f5f2
 * https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-vsdx/550dd5fb-2388-41c9-867d-3a8af03c94b8
 */
import type { Cells, Sheet } from './sheet';
import type { VisioTheme } from './theme';
import { drawingPaint, integer, type ThemeColorSource } from './theme-color';

export interface ThemeResources {
	themes?: VisioTheme[];
	/** What an index of 65534 inherits: the cells of the page, with those of the groups around. */
	pageCells?: Cells;
	/** Verified ID 0 / NameU No Style, for explicitly selected root formatting. */
	rootSheet?: Sheet;
}
const cellNumber = (cells: Cells | undefined, name: string) => integer(cells?.get(name)?.value);
/** Only saved zero, or saved page inheritance to zero, explicitly selects root formats. */
export function rootThemeSelected(cells: Cells, resources: ThemeResources): boolean {
	const local = cellNumber(cells, 'ColorSchemeIndex');
	return (
		local === 0 || (local === 65534 && cellNumber(resources.pageCells, 'ColorSchemeIndex') === 0)
	);
}

const INHERITED = [
	'ColorSchemeIndex',
	'EffectSchemeIndex',
	'ConnectorSchemeIndex',
	'FontSchemeIndex',
	'ThemeIndex',
	'VariationColorIndex',
	'VariationStyleIndex',
];
/** The resources for the members of a group: Visio 16 lets them inherit each index it sets. */
export function memberResources<T extends ThemeResources>(group: Cells, resources: T): T {
	const own = INHERITED.flatMap((name) => {
		const cell = group.get(name);
		return cell?.value === undefined || cell.value === '65534' ? [] : [[name, cell] as const];
	});
	return own.length
		? { ...resources, pageCells: new Map([...(resources.pageCells ?? []), ...own]) }
		: resources;
}

function inheritedIndex(
	cells: Cells,
	page: Cells | undefined,
	name: string,
	fallback: number | undefined,
): number | undefined {
	const local = cellNumber(cells, name);
	if (cells.has(name) && local === undefined) return undefined;
	if (local !== undefined && local !== 65534) return local;
	const value = cellNumber(page, name);
	return page?.has(name) && value === undefined ? undefined : (value ?? fallback);
}
function themeFor(
	themes: VisioTheme[],
	id: number | undefined,
	key: 'colorId' | 'effectId' | 'connectorId' | 'themeId',
): VisioTheme | undefined {
	if (id === undefined || id === 0 || id >= 65534) return undefined;
	// A page that mixes schemes makes Visio save a part for each mix, which repeats the shared ones.
	// The repeats are the same; Visio 16 mostly takes the last part when they are made to differ.
	return themes.filter((theme) => theme[key] === id).at(-1);
}
const QUICK_COLORS = [
	'dk1',
	'lt1',
	'accent1',
	'accent2',
	'accent3',
	'accent4',
	'accent5',
	'accent6',
	'bkgnd',
];
/**
 * The colour of a Quick Style colour index: 0-8 name a scheme colour, 100-106 and 200-206 one of
 * the variant's seven (MS-VSDX 2.4.4.270 leaves the 200s out). In a variant there is none of, Visio
 * 16 reads the seven as the six accents and the dark colour, and any other index as the first accent.
 */
function quickColor(
	theme: VisioTheme,
	index: number | undefined,
	variant: number | undefined,
): string | undefined {
	if (index === undefined) return undefined;
	const own = QUICK_COLORS[index];
	const plain = index >= 100 && index <= 106 && variant !== undefined && theme.monotone[variant];
	const varied = plain ? 0 : index >= 200 ? index - 200 : index - 100;
	const color = own
		? theme.colors.get(own)
		: varied >= 0 && varied <= 6 && variant !== undefined
			? (theme.variants[variant]?.get(String(varied + 1)) ??
				theme.colors.get(varied === 6 ? 'dk1' : `accent${varied + 1}`))
			: undefined;
	return drawingPaint(color ?? theme.colors.get('accent1'), theme.colors)?.color;
}
export type ThemeCategory = 'Fill' | 'Line' | 'Font' | 'Effects';
export interface ThemeSelection {
	/** The theme of the effect or connector scheme. */
	theme: VisioTheme;
	connector: boolean;
	/** Whether the theme's line ends apply: to a connector that Visio routes, or by type 3. */
	ends: boolean;
	matrix: number;
	/** Undefined when the scheme has no format for the matrix; Visio then uses a plain one. */
	format: Element | undefined;
}
/** Select saved format indices independently of colors, except explicit root-format selection. */
export function themeSelection(
	cells: Cells,
	category: ThemeCategory,
	resources: ThemeResources,
): ThemeSelection | undefined {
	// Root selection is authoritative even when its saved cache is absent or unusable.
	if (rootThemeSelected(cells, resources) || !resources.themes?.length) return undefined;
	const type = cells.has('QuickStyleType') ? cellNumber(cells, 'QuickStyleType') : 0;
	if (type === undefined) return undefined;
	const oneD = cellNumber(cells, 'OneD') === 1 || (cells.has('BeginX') && cells.has('EndX'));
	// 0 goes by the shape, 1 and 3 are connectors, 2 and anything else is a two-dimensional shape.
	const connector = type === 1 || type === 3 || (type === 0 && oneD);
	const scheme = connector ? 'ConnectorSchemeIndex' : 'EffectSchemeIndex';
	const theme = themeFor(
		resources.themes,
		inheritedIndex(cells, resources.pageCells, scheme, 0),
		connector ? 'connectorId' : 'effectId',
	);
	if (!theme) return undefined;
	let matrix = cellNumber(cells, `QuickStyle${category}Matrix`);
	if (matrix === undefined) return undefined;
	if (matrix >= 100 && matrix <= 103) {
		const variant = inheritedIndex(cells, resources.pageCells, 'VariationStyleIndex', 0) ?? -1;
		// The variants belong to the theme as a whole; a drawing without that index has the scheme's.
		const id = inheritedIndex(cells, resources.pageCells, 'ThemeIndex', undefined);
		const whole = id === 0 ? undefined : (themeFor(resources.themes, id, 'themeId') ?? theme);
		const style = whole?.variationStyles[variant]?.[matrix - 100];
		const name = category === 'Effects' ? 'effect' : category.toLowerCase();
		matrix = integer(style?.getAttribute(`${name}Idx`)) ?? 1;
	}
	// Visio 16 takes the first format for an index or a variant there is none of.
	if (matrix > 6) matrix = 1;
	const list = {
		Fill: connector ? theme.connectorFills : theme.fills,
		Line: connector ? theme.connectorLines : theme.lines,
		Font: connector ? theme.connectorFonts : theme.fonts,
		Effects: connector ? theme.connectorEffects : theme.effects,
	}[category];
	// Visio 16 reads no more than three paint formats of a connector scheme.
	const last = connector && category !== 'Effects' ? 3 : 6;
	return {
		theme,
		connector,
		ends: type === 3 || (type === 0 && oneD && !!((cellNumber(cells, 'ObjType') ?? 0) & 2)),
		matrix,
		format: matrix >= 1 && matrix <= last ? list[matrix - 1] : undefined,
	};
}
export const themeFormat = (
	cells: Cells,
	category: ThemeCategory,
	resources: ThemeResources,
): Element | undefined => themeSelection(cells, category, resources)?.format;

/**
 * The colour `phClr` stands for in a category's formats, and the scheme its other names refer to.
 * Both are empty without a colour scheme; the formats of an effect scheme still hold then.
 */
export function themeBaseColor(
	cells: Cells,
	category: 'Fill' | 'Line' | 'Font' | 'Shadow',
	resources: ThemeResources,
): { colors: ReadonlyMap<string, ThemeColorSource>; base: string | undefined } {
	const id = inheritedIndex(cells, resources.pageCells, 'ColorSchemeIndex', 0);
	const theme = themeFor(resources.themes ?? [], id, 'colorId');
	if (!theme) return { colors: new Map(), base: undefined };
	const variant = inheritedIndex(cells, resources.pageCells, 'VariationColorIndex', 0);
	const name = `QuickStyle${category}Color`;
	// The default of Visio's own styles: the first variant colour.
	const base = quickColor(theme, cells.has(name) ? cellNumber(cells, name) : 100, variant);
	return { colors: theme.colors, base };
}
