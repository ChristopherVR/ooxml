import { applyColorTransformListTo } from '../core/color/color-transforms';
import { isThemeColorSchemeName, resolveThemeColorRef } from '../core/color/theme-color-ref';
import {
	normalizeTableStyleGuid,
	resolveTableBackgroundFillRef,
} from '../core/core/runtime/table-style-entry-parse';
import type {
	ParsedTableStyleFill,
	ParsedTableStyleText,
	PptxData,
	PptxElement,
	PptxSlide,
} from '../core/types';
import { at } from '../../geometry/indexed';
import { CELL_EDGES, CELL_EDGE_KEYS } from './svg-table-cell';
import { tableStyleBorders } from './static-table-borders';
import { resolveTableCellStyle, type ParsedTableStyle } from '../core/utils/table-style-resolver';
import { buildThemeColorMap } from '../core/utils/theme-switching';
import { resolveTableStyleLineRef } from '../core/core/runtime/table-style-line-ref';
import { getBuiltinTableStyle } from 'ooxml-core/pptx/editor/render/table-style-builtins';

type TableContext = Pick<PptxData, 'tableStyleMap' | 'themeColorMap' | 'theme'>;

type ResolveColor = (
	explicit: string | undefined,
	scheme: string | undefined,
	tint: number | undefined,
	shade: number | undefined,
	luminance?: Pick<ParsedTableStyleFill, 'lumMod' | 'lumOff'>,
) => string | undefined;

/** A colour with an `a:alpha`, laid over an opaque colour when the cell has one below it. */
function translucent(color: string, alpha: number | undefined, below: string | undefined): string {
	if (alpha === undefined || alpha >= 100_000) return color;
	const share = Math.max(0, alpha / 100_000);
	const channels = (hex: string) =>
		[1, 3, 5].map((start) => Number.parseInt(hex.slice(start, start + 2), 16));
	const top = channels(color);
	if (!below || !/^#[0-9a-f]{6}$/iu.test(below)) return `rgba(${top.join(', ')}, ${share})`;
	const under = channels(below);
	return `rgb(${top
		.map((channel, index) => Math.round(channel * share + at(under, index) * (1 - share)))
		.join(', ')})`;
}

/** The fill with every theme colour it names replaced by the colour itself. */
function explicitFill(fill: ParsedTableStyleFill, resolve: ResolveColor): ParsedTableStyleFill {
	const color = resolve(fill.color, fill.schemeColor, fill.tint, fill.shade, fill);
	return {
		schemeColor: '',
		...(fill.image && { image: fill.image }),
		...(color && {
			color: fill.gradient || fill.pattern ? color : translucent(color, fill.alpha, undefined),
		}),
		...(fill.alpha !== undefined && { alpha: fill.alpha }),
		...(fill.gradient && {
			gradient: {
				...fill.gradient,
				stops: fill.gradient.stops.map((stop) => ({
					...stop,
					fill: explicitFill(stop.fill, resolve),
				})),
			},
		}),
		...(fill.pattern && {
			pattern: {
				preset: fill.pattern.preset,
				...(fill.pattern.foreground && {
					foreground: explicitFill(fill.pattern.foreground, resolve),
				}),
				...(fill.pattern.background && {
					background: explicitFill(fill.pattern.background, resolve),
				}),
			},
		}),
	};
}

/** Resolve solid header and row-band styles for a static renderer's table copy. */
export function withStaticTableStyles(
	slide: PptxSlide,
	context: TableContext,
	note: (message: string) => void,
): PptxSlide {
	const colorMap =
		context.themeColorMap ??
		(context.theme?.colorScheme && buildThemeColorMap(context.theme.colorScheme));
	const resolveColor: ResolveColor = (explicit, scheme, tint, shade, { lumMod, lumOff } = {}) => {
		const resolved = isThemeColorSchemeName(scheme)
			? (resolveThemeColorRef({ scheme }, colorMap) ?? explicit)
			: explicit;
		if (!resolved) return undefined;
		return applyColorTransformListTo(resolved, [
			...(tint !== undefined ? [{ name: 'tint', value: String(tint) }] : []),
			...(shade !== undefined ? [{ name: 'shade', value: String(shade) }] : []),
			...(lumMod !== undefined ? [{ name: 'lumMod', value: String(lumMod) }] : []),
			...(lumOff !== undefined ? [{ name: 'lumOff', value: String(lumOff) }] : []),
		]);
	};
	const unsupported = () =>
		note('Some table styles use the static renderer’s fallback for unsupported fills or banding.');
	function prepare(element: PptxElement): PptxElement {
		if (element.hidden) return element;
		if (element.type === 'group') return { ...element, children: element.children.map(prepare) };
		if (element.type !== 'table' || !element.tableData) return element;
		const table = element.tableData;
		const id = table.tableStyleId;
		if (!id) return element;
		const entry =
			context.tableStyleMap?.[id] ??
			context.tableStyleMap?.[normalizeTableStyleGuid(id)] ??
			getBuiltinTableStyle(id);
		if (!entry) {
			unsupported();
			return element;
		}
		const style: ParsedTableStyle = {};
		let whole: string | undefined;
		const part = (
			key:
				| 'wholeTbl'
				| 'band1H'
				| 'band2H'
				| 'band1V'
				| 'band2V'
				| 'firstRow'
				| 'lastRow'
				| 'firstCol'
				| 'lastCol',
			fill: ParsedTableStyleFill | undefined,
			text: ParsedTableStyleText | undefined,
		) => {
			const background =
				fill && !fill.noFill
					? resolveColor(fill.color, fill.schemeColor, fill.tint, fill.shade, fill)
					: undefined;
			// A fill the cells cannot carry is left out; the part keeps its text and its lines.
			const plain =
				background &&
				!fill?.gradient &&
				!fill?.pattern &&
				!fill?.image &&
				translucent(background, fill?.alpha, key === 'wholeTbl' ? undefined : whole);
			if (key === 'wholeTbl') whole = plain || undefined;
			if (fill && !fill.noFill && !plain) unsupported();
			style[key] = {
				...(plain && { fill: { color: plain } }),
				...(text && {
					text: {
						bold: text.bold,
						italic: text.italic,
						color: resolveColor(
							text.fontColor,
							text.fontSchemeColor,
							text.fontTint,
							text.fontShade,
						),
					},
				}),
			};
		};
		part('wholeTbl', entry.wholeTblFill, entry.wholeTblText);
		const { fill, fillRef } = entry.tableBackground ?? {};
		const behind =
			fill ??
			// Only a style of the file has it resolved.
			(fillRef && resolveTableBackgroundFillRef(fillRef, context.theme?.formatScheme, colorMap));
		const backdrop = [table.tableFill, behind].find((fill) => fill && !fill.noFill);
		if (backdrop?.image && !backdrop.image.data) unsupported();
		if (table.bandedRows) {
			part('band1H', entry.band1HFill, entry.band1HText);
			part('band2H', entry.band2HFill, entry.band2HText);
		}
		if (table.bandedColumns) {
			part('band1V', entry.band1VFill, entry.band1VText);
			part('band2V', entry.band2VFill, entry.band2VText);
		}
		if (table.firstRowHeader) part('firstRow', entry.firstRowFill, entry.firstRowText);
		if (table.lastRow) part('lastRow', entry.lastRowFill, entry.lastRowText);
		if (table.firstCol) part('firstCol', entry.firstColFill, entry.firstColText);
		if (table.lastCol) part('lastCol', entry.lastColFill, entry.lastColText);
		const flags = {
			firstRow: Boolean(table.firstRowHeader),
			lastRow: Boolean(table.lastRow),
			firstCol: Boolean(table.firstCol),
			lastCol: Boolean(table.lastCol),
			bandedRows: Boolean(table.bandedRows),
			bandedColumns: Boolean(table.bandedColumns),
			bandRowCycle: Math.max(1, table.bandRowCycle ?? 1),
			bandColCycle: Math.max(1, table.bandColCycle ?? 1),
		};
		const rows = table.rows.map((row, ri) => ({
			...row,
			cells: row.cells.map((cell, ci) => {
				const resolved = resolveTableCellStyle(
					ri,
					ci,
					table.rows.length,
					row.cells.length,
					flags,
					style,
				);
				if (cell.style?.fillMode && cell.style.fillMode !== 'solid')
					delete resolved.backgroundColor;
				const borders = tableStyleBorders(
					entry,
					table,
					{
						row: ri,
						column: ci,
						lastRow: ri + Math.max(1, cell.rowSpan ?? 1) - 1,
						lastColumn: ci + Math.max(1, cell.gridSpan ?? 1) - 1,
						rows: table.rows.length,
						columns: row.cells.length,
					},
					(line) => resolveColor(line.color, line.schemeColor, line.tint, line.shade, line),
					(ref) => resolveTableStyleLineRef(ref, context.theme?.formatScheme, colorMap),
				);
				const tableStyleEdges = { ...borders.tableStyleEdges };
				for (const edge of CELL_EDGES) {
					const keys = CELL_EDGE_KEYS[edge];
					if (cell.style?.[keys.width] !== undefined || cell.style?.[keys.color] !== undefined)
						delete tableStyleEdges[edge];
				}
				return { ...cell, style: { ...resolved, ...borders, ...cell.style, tableStyleEdges } };
			}),
		}));
		return {
			...element,
			tableData: { ...table, rows, tableFill: backdrop && explicitFill(backdrop, resolveColor) },
		};
	}
	return { ...slide, elements: slide.elements.map(prepare) };
}
