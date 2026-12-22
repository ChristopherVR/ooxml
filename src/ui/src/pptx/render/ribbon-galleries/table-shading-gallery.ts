/**
 * Table Design > Shading: the deck's Theme Colors (each base colour over its five lighter and
 * darker steps), Office's Standard Colors, the viewer's Recent Colors, No Fill, More Fill Colors
 * and Eyedropper, applied as the `a:tcPr` fill of the selected cells, or of every cell when the
 * table frame is selected. The colour picker is the one Pen Color shares
 * (`gallery-colour-sections.ts`).
 *
 * A theme pick stores the scheme reference (`backgroundColorRef`), so the saved cell keeps
 * `a:schemeClr` with its `lumMod`/`lumOff` and follows a theme change, as PowerPoint's does. A
 * standard, recent or custom colour is a plain sRGB fill; More Fill Colors and Eyedropper add
 * theirs to Recent Colors. No Fill writes an explicit `a:noFill`, so the cell no longer shows
 * the table style's fill. The gradient variations are in `table-shading-gradients.ts`. PowerPoint's
 * Picture, Texture and Table Background entries are not offered here.
 *
 * @module render/ribbon-galleries/table-shading-gallery
 */
import type { PptxTableCellStyle } from 'ooxml-core/pptx';

import {
	colourGalleryFooter,
	colourGallerySections,
	resolveColourGalleryPick,
} from './gallery-colour-sections';
import type { RibbonGalleryModule } from './gallery-module';
import type { RibbonGalleryContext } from './gallery-types';
import { styleCells } from './table-layout-ops';
import { shadingGradientFill, shadingGradientSections } from './table-shading-gradients';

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

export const TABLE_SHADING_GALLERY: RibbonGalleryModule = {
	build(ctx) {
		const style = currentStyle(ctx);
		const current = solid(style)
			? { hex: style?.backgroundColor, ref: style?.backgroundColorRef }
			: undefined;
		return {
			id: 'tableShading',
			labelKey: 'pptx.gallery.tableDesign.shading',
			label: 'Shading',
			disabled: ctx.element?.type !== 'table',
			sections: [...colourGallerySections(ctx, current), ...shadingGradientSections(style, ctx)],
			footer: [
				{ id: NO_FILL, labelKey: 'pptx.gallery.tableDesign.shading.noFill', label: 'No Fill' },
				...colourGalleryFooter(
					'pptx.gallery.tableDesign.shading.moreColors',
					'More Fill Colors...',
					current?.hex,
				),
			],
		};
	},
	apply(itemId, ctx, action) {
		const element = ctx.element;
		if (element?.type !== 'table') {
			return null;
		}
		const cells = ctx.selectedTableCells ?? [];
		if (itemId === NO_FILL) {
			return fillCells(element, cells, { fillMode: 'none' });
		}
		const gradient = shadingGradientFill(itemId, currentStyle(ctx), ctx);
		if (gradient) {
			return fillCells(element, cells, gradient);
		}
		const pick = resolveColourGalleryPick(itemId, ctx, action);
		if (!pick) {
			return null;
		}
		return fillCells(element, cells, {
			fillMode: 'solid',
			backgroundColor: pick.hex,
			...(pick.ref && { backgroundColorRef: pick.ref }),
		});
	},
};
