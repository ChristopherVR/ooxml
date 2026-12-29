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
 * the table style's fill. The gradient variations are in `table-shading-gradients.ts` and Table
 * Background in `table-background.ts`. Texture fills them with a tiled
 * picture of our own (`table-shading-textures.ts`), since PowerPoint's textures are Microsoft's
 * pictures, and Picture with a picture file.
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
import {
	TABLE_BACKGROUND_FOOTER,
	TABLE_BACKGROUND_PICTURE_ID,
	tableBackgroundFill,
	tableBackgroundSection,
	withTableBackground,
} from './table-background';
import { styleCells } from './table-layout-ops';
import { shadingGradientFill, shadingGradientSections } from './table-shading-gradients';
import { shadingTextureFill, shadingTextureSection } from './table-shading-textures';

const NO_FILL = 'noFill';
const PICTURE = 'picture';

const PICTURE_DATA = /^data:image\/(?:png|jpeg|gif|bmp);base64,[a-z0-9+/]/iu;
/**
 * Every filled cell holds the picture's data, and a shared session sends a table as one text that
 * has to stay under its largest update (32 MB), so the copies together are kept under this.
 */
const MAX_PICTURE_DATA = 24 * 1024 * 1024;

/** The fill keys a Shading pick replaces, so a gradient, pattern or picture does not win. */
const FILL_KEYS: ReadonlyArray<keyof PptxTableCellStyle> = [
	'backgroundColor',
	'backgroundAlpha',
	'patternFillForegroundAlpha',
	'patternFillBackgroundAlpha',
	'backgroundImageFillOpacity',
	'backgroundColorXml',
	'backgroundColorRef',
	'fillMode',
	'gradientFillStops',
	'gradientFillAngle',
	'gradientFillType',
	'gradientFillPathType',
	'gradientFillFocalPoint',
	'gradientFillFillToRect',
	'gradientFillTileRect',
	'gradientFillCss',
	'patternFillPreset',
	'patternFillForeground',
	'patternFillBackground',
	'backgroundImageFillPath',
	'backgroundImageFillData',
	'backgroundImageFillTile',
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

/** The largest picture file the selected cells (every cell, without a selection) can take. */
function maxPictureBytes(ctx: RibbonGalleryContext, copies?: number): number {
	const rows = ctx.element?.type === 'table' ? (ctx.element.tableData?.rows ?? []) : [];
	const all = rows.reduce((count, row) => count + row.cells.length, 0);
	const cells = copies ?? Math.max(1, ctx.selectedTableCells?.length || all);
	// Base64 is four characters for three bytes.
	return Math.floor((MAX_PICTURE_DATA / cells) * 0.75) - 64;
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
			sections: [
				...colourGallerySections(ctx, current),
				...shadingGradientSections(style, ctx),
				shadingTextureSection(style),
				tableBackgroundSection(ctx),
			],
			footer: [
				{ id: NO_FILL, labelKey: 'pptx.gallery.tableDesign.shading.noFill', label: 'No Fill' },
				...colourGalleryFooter(
					'pptx.gallery.tableDesign.shading.moreColors',
					'More Fill Colors...',
					current?.hex,
				),
				{
					id: PICTURE,
					labelKey: 'pptx.gallery.tableDesign.shading.picture',
					label: 'Picture...',
					input: 'picture',
					maxBytes: maxPictureBytes(ctx),
				},
				{
					id: TABLE_BACKGROUND_PICTURE_ID,
					labelKey: 'pptx.gallery.tableDesign.shading.backgroundPicture',
					label: 'Table Background Picture...',
					input: 'picture',
					maxBytes: maxPictureBytes(ctx, 1),
				},
				...TABLE_BACKGROUND_FOOTER,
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
		if (itemId === TABLE_BACKGROUND_PICTURE_ID) {
			const longest = Math.ceil((maxPictureBytes(ctx, 1) * 4) / 3) + 64;
			if (!action || action.length > longest || !PICTURE_DATA.test(action)) return null;
			return withTableBackground(element, { schemeColor: '', image: { data: action } });
		}
		if (itemId === PICTURE) {
			const longest = Math.ceil((maxPictureBytes(ctx) * 4) / 3) + 64;
			if (!action || action.length > longest || !PICTURE_DATA.test(action)) return null;
			return fillCells(element, cells, { fillMode: 'image', backgroundImageFillData: action });
		}
		const background = tableBackgroundFill(itemId, ctx, action);
		if (background) {
			return withTableBackground(element, background);
		}
		const texture = shadingTextureFill(itemId);
		if (texture) {
			return fillCells(element, cells, texture);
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
