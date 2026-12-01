import { applyColorTransformListTo } from '../core/color/color-transforms';
import { isThemeColorSchemeName, resolveThemeColorRef } from '../core/color/theme-color-ref';
import { normalizeTableStyleGuid } from '../core/core/runtime/table-style-entry-parse';
import type {
	ParsedTableStyleFill,
	ParsedTableStyleText,
	PptxData,
	PptxElement,
	PptxSlide,
} from '../core/types';
import { resolveTableCellStyle, type ParsedTableStyle } from '../core/utils/table-style-resolver';
import { buildThemeColorMap } from '../core/utils/theme-switching';
import { getBuiltinTableStyle } from 'ooxml-core/pptx/editor/render/table-style-builtins';

type TableContext = Pick<PptxData, 'tableStyleMap' | 'themeColorMap' | 'theme'>;

/** Resolve solid header and row-band styles for the PDF renderer's table copy. */
export function withPdfTableStyles(
	slide: PptxSlide,
	context: TableContext,
	note: (message: string) => void,
): PptxSlide {
	const colorMap =
		context.themeColorMap ??
		(context.theme?.colorScheme && buildThemeColorMap(context.theme.colorScheme));
	const resolveColor = (
		explicit: string | undefined,
		scheme: string | undefined,
		tint: number | undefined,
		shade: number | undefined,
	) => {
		const resolved = isThemeColorSchemeName(scheme)
			? (resolveThemeColorRef({ scheme }, colorMap) ?? explicit)
			: explicit;
		if (!resolved) return undefined;
		return applyColorTransformListTo(resolved, [
			...(tint !== undefined ? [{ name: 'tint', value: String(tint) }] : []),
			...(shade !== undefined ? [{ name: 'shade', value: String(shade) }] : []),
		]);
	};
	const unsupported = (element: PptxElement) => {
		note('Some table styles use the static renderer’s fallback for unsupported fills or banding.');
		return element;
	};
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
		if (!entry) return unsupported(element);
		const style: ParsedTableStyle = {};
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
					? resolveColor(fill.color, fill.schemeColor, fill.tint, fill.shade)
					: undefined;
			if (
				fill &&
				!fill.noFill &&
				(!background ||
					fill.gradient ||
					fill.pattern ||
					fill.image ||
					(fill.alpha !== undefined && fill.alpha !== 100_000))
			)
				return false;
			style[key] = {
				...(background && { fill: { color: background } }),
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
			return true;
		};
		const wholeFill = [entry.wholeTblFill, table.tableFill, entry.tableBackground?.fill].find(
			(fill) => fill && !fill.noFill,
		);
		if (
			!part('wholeTbl', wholeFill, entry.wholeTblText) ||
			(table.bandedRows &&
				(!part('band1H', entry.band1HFill, entry.band1HText) ||
					!part('band2H', entry.band2HFill, entry.band2HText))) ||
			(table.bandedColumns &&
				(!part('band1V', entry.band1VFill, entry.band1VText) ||
					!part('band2V', entry.band2VFill, entry.band2VText))) ||
			(table.firstRowHeader && !part('firstRow', entry.firstRowFill, entry.firstRowText)) ||
			(table.lastRow && !part('lastRow', entry.lastRowFill, entry.lastRowText)) ||
			(table.firstCol && !part('firstCol', entry.firstColFill, entry.firstColText)) ||
			(table.lastCol && !part('lastCol', entry.lastColFill, entry.lastColText))
		)
			return unsupported(element);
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
				return { ...cell, style: { ...resolved, ...cell.style } };
			}),
		}));
		return { ...element, tableData: { ...table, rows } };
	}
	return { ...slide, elements: slide.elements.map(prepare) };
}
