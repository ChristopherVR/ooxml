/**
 * Table Design > Shading: the deck's Theme Colors (each base colour over its five lighter and
 * darker steps), Office's Standard Colors and No Fill, applied as the `a:tcPr` fill of the
 * selected cells, or of every cell when the table frame is selected.
 *
 * A theme pick stores the scheme reference (`backgroundColorRef`), so the saved cell keeps
 * `a:schemeClr` with its `lumMod`/`lumOff` and follows a theme change, as PowerPoint's does. A
 * standard colour is a plain sRGB fill. No Fill writes an explicit `a:noFill`, so the cell no
 * longer shows the table style's fill. PowerPoint's More Fill Colors, Eyedropper, Picture,
 * Gradient, Texture and Table Background entries are not offered here; the Inspector keeps the
 * custom colour, gradient and pattern fills.
 *
 * @module render/ribbon-galleries/table-shading-gallery
 */
import { OFFICE_STANDARD_COLORS } from 'ooxml-core/color';
import type { PptxTableCellStyle, PptxThemeColorRef } from 'ooxml-core/pptx';

import {
	buildThemeColorSwatchGrid,
	THEME_COLOR_SWATCH_COLUMN_LABEL_KEYS,
	THEME_COLOR_SWATCH_VARIANT_LABEL_KEYS,
	type ThemeColorSwatch,
	type ThemeColorSwatchColumn,
} from '../theme-color-swatches';
import type { RibbonGalleryModule } from './gallery-module';
import type { RibbonGalleryContext, RibbonGalleryItem } from './gallery-types';
import { styleCells } from './table-layout-ops';

const TILE = 16;
const HEX = /^#[0-9a-f]{6}$/iu;
const NO_FILL = 'noFill';

/** The fill keys a Shading pick replaces, so a gradient, pattern or picture does not win. */
const FILL_KEYS: ReadonlyArray<keyof PptxTableCellStyle> = [
	'backgroundColor',
	'backgroundColorXml',
	'backgroundColorRef',
	'fillMode',
	'gradientFillStops',
	'gradientFillAngle',
	'gradientFillType',
	'gradientFillPathType',
	'gradientFillFocalPoint',
	'gradientFillFillToRect',
	'gradientFillCss',
	'patternFillPreset',
	'patternFillForeground',
	'patternFillBackground',
	'backgroundImageFillPath',
	'backgroundImageFillData',
];

/** PowerPoint's Standard Colors row, with the dictionary key of each name. */
const STANDARD = OFFICE_STANDARD_COLORS.map((swatch) => {
	const name = swatch.label.replace(/\s+(\w)/gu, (_, letter: string) => letter.toUpperCase());
	const id = name.charAt(0).toLowerCase() + name.slice(1);
	return { id: `standard-${id}`, key: `pptx.colorPicker.officeStandard.${id}`, ...swatch };
});

interface ThemeEntry {
	id: string;
	swatch: ThemeColorSwatch;
}

/** The columns the grid can draw whole (a base colour and its five steps). */
function drawable(columns: readonly ThemeColorSwatchColumn[]): ThemeColorSwatchColumn[] {
	return columns.filter(
		(column) =>
			column.variants.length === 5 &&
			column.variants.every((swatch: ThemeColorSwatch) => swatch.variant),
	);
}

/** Row by row, as PowerPoint lays the grid out: the base colours, then each step. */
function themeEntries(columns: readonly ThemeColorSwatchColumn[]): ThemeEntry[] {
	const entries: ThemeEntry[] = columns.map((column) => ({
		id: `theme-${column.scheme}`,
		swatch: column.base,
	}));
	for (let step = 0; step < 5; step++) {
		for (const column of columns) {
			const swatch = column.variants[step];
			if (swatch?.variant) {
				entries.push({
					id: `theme-${column.scheme}-${swatch.variant.kind}-${swatch.variant.percent}`,
					swatch,
				});
			}
		}
	}
	return entries;
}

/** A filled square; the colour is checked against `#rrggbb`, never user text. */
function tile(hex: string): string {
	const fill = HEX.test(hex) ? hex : '#000000';
	return `<svg xmlns="http://www.w3.org/2000/svg" width="${TILE}" height="${TILE}" viewBox="0 0 16 16" role="img" aria-hidden="true"><rect x="0.5" y="0.5" width="15" height="15" fill="${fill}" stroke="currentColor" stroke-opacity="0.35"/></svg>`;
}

function themeItem(entry: ThemeEntry, applied: boolean): RibbonGalleryItem {
	const { ref, variant, hex, label } = entry.swatch;
	const columnKey = THEME_COLOR_SWATCH_COLUMN_LABEL_KEYS[ref.scheme] ?? '';
	const columnLabel = label.split(',')[0] ?? label;
	if (!variant) {
		return { id: entry.id, labelKey: columnKey, label, previewSvg: tile(hex), applied };
	}
	return {
		id: entry.id,
		labelKey: THEME_COLOR_SWATCH_VARIANT_LABEL_KEYS[variant.kind],
		labelParams: { percent: variant.percent },
		labelParamKeys: { color: { key: columnKey, fallback: columnLabel } },
		label,
		previewSvg: tile(hex),
		applied,
	};
}

function sameRef(a: PptxThemeColorRef | undefined, b: PptxThemeColorRef): boolean {
	return (
		a !== undefined &&
		a.scheme === b.scheme &&
		a.lumMod === b.lumMod &&
		a.lumOff === b.lumOff &&
		a.tint === undefined &&
		a.shade === undefined
	);
}

/** The style of the first selected cell, or of the top-left cell when the frame is selected. */
function currentStyle(ctx: RibbonGalleryContext): PptxTableCellStyle | undefined {
	const element = ctx.element;
	if (element?.type !== 'table' || !element.tableData) {
		return undefined;
	}
	const first = (ctx.selectedTableCells ?? [])[0];
	const cell = first
		? element.tableData.rows[first.row]?.cells[first.column]
		: element.tableData.rows[0]?.cells[0];
	return cell?.style;
}

/** True when the cell carries a plain solid fill (not a gradient, pattern or picture). */
function solid(style: PptxTableCellStyle | undefined): boolean {
	return (
		style?.backgroundColor !== undefined &&
		(style.fillMode === undefined || style.fillMode === 'solid')
	);
}

/** Write `fill` on the cells and drop every other fill key they carried. */
function fillCells(
	element: Parameters<typeof styleCells>[0],
	cells: Parameters<typeof styleCells>[1],
	fill: Partial<PptxTableCellStyle>,
) {
	return styleCells(
		element,
		cells,
		fill,
		FILL_KEYS.filter((key) => !(key in fill)),
	);
}

function grid(ctx: RibbonGalleryContext): ThemeColorSwatchColumn[] {
	return drawable(buildThemeColorSwatchGrid(ctx.themeColorMap));
}

export const TABLE_SHADING_GALLERY: RibbonGalleryModule = {
	build(ctx) {
		const style = currentStyle(ctx);
		const columns = grid(ctx);
		const isSolid = solid(style);
		const hex = style?.backgroundColor?.toLowerCase();
		const sections = [];
		if (columns.length > 0) {
			sections.push({
				id: 'theme',
				titleKey: 'pptx.colorPicker.themeColors',
				title: 'Theme Colors',
				columns: columns.length,
				tileWidth: TILE,
				tileHeight: TILE,
				items: themeEntries(columns).map((entry) =>
					themeItem(entry, isSolid && sameRef(style?.backgroundColorRef, entry.swatch.ref)),
				),
			});
		}
		sections.push({
			id: 'standard',
			titleKey: 'pptx.colorPicker.standardColors',
			title: 'Standard Colors',
			columns: STANDARD.length,
			tileWidth: TILE,
			tileHeight: TILE,
			items: STANDARD.map((swatch) => ({
				id: swatch.id,
				labelKey: swatch.key,
				label: swatch.label,
				previewSvg: tile(swatch.hex),
				applied: isSolid && !style?.backgroundColorRef && hex === swatch.hex,
			})),
		});
		return {
			id: 'tableShading',
			labelKey: 'pptx.gallery.tableDesign.shading',
			label: 'Shading',
			disabled: ctx.element?.type !== 'table',
			sections,
			footer: [
				{ id: NO_FILL, labelKey: 'pptx.gallery.tableDesign.shading.noFill', label: 'No Fill' },
			],
		};
	},
	apply(itemId, ctx) {
		const element = ctx.element;
		if (element?.type !== 'table') {
			return null;
		}
		const cells = ctx.selectedTableCells ?? [];
		if (itemId === NO_FILL) {
			return fillCells(element, cells, { fillMode: 'none' });
		}
		const standard = STANDARD.find((swatch) => swatch.id === itemId);
		if (standard) {
			return fillCells(element, cells, { fillMode: 'solid', backgroundColor: standard.hex });
		}
		const theme = themeEntries(grid(ctx)).find((entry) => entry.id === itemId);
		if (!theme) {
			return null;
		}
		return fillCells(element, cells, {
			fillMode: 'solid',
			backgroundColor: theme.swatch.hex,
			backgroundColorRef: { ...theme.swatch.ref },
		});
	},
};
