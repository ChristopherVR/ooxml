/**
 * Table Design > Shading > Table Background: the fill of the table itself (`a:tblPr`), under every
 * cell. It shows where neither the cell nor the table style has a fill of its own. The gallery
 * offers the base theme colours, kept as theme colours, the Standard Colors and a colour of the
 * user's own; the lighter and darker theme steps are left out because the table fill's model has
 * no room for them.
 *
 * @module render/ribbon-galleries/table-background
 */
import type { ParsedTableStyleFill, TablePptxElement } from 'ooxml-core/pptx';

import {
	compactColourSection,
	MORE_COLORS_ID,
	resolveColourGalleryPick,
} from './gallery-colour-sections';
import type {
	RibbonGalleryAction,
	RibbonGalleryApplyResult,
	RibbonGalleryContext,
	RibbonGallerySection,
} from './gallery-types';

const PREFIX = 'background-';
const NONE = `${PREFIX}none`;

/** The table's own fill when it is one plain colour. */
function current(fill: ParsedTableStyleFill | undefined) {
	if (!fill || fill.noFill || fill.gradient || fill.pattern || fill.image) return undefined;
	const adjusted = [fill.tint, fill.shade, fill.alpha].some((value) => value !== undefined);
	if (adjusted) return undefined;
	return fill.schemeColor ? { scheme: fill.schemeColor } : { hex: fill.color };
}

export function tableBackgroundSection(ctx: RibbonGalleryContext): RibbonGallerySection {
	const fill = ctx.element?.type === 'table' ? ctx.element.tableData?.tableFill : undefined;
	return compactColourSection(
		ctx,
		PREFIX,
		{
			titleKey: 'pptx.gallery.tableDesign.shading.background',
			title: 'Table Background',
		},
		current(fill),
	);
}

export const TABLE_BACKGROUND_FOOTER: readonly RibbonGalleryAction[] = [
	{
		id: `${PREFIX}${MORE_COLORS_ID}`,
		labelKey: 'pptx.gallery.tableDesign.shading.moreBackground',
		label: 'More Table Background Colors...',
		input: 'color',
	},
	{
		id: NONE,
		labelKey: 'pptx.gallery.tableDesign.shading.noBackground',
		label: 'No Table Background',
	},
];

/** The table fill `itemId` stands for, or undefined when it is not a Table Background entry. */
export function tableBackgroundFill(
	itemId: string,
	ctx: RibbonGalleryContext,
	action?: string,
): ParsedTableStyleFill | undefined {
	// An explicit `a:noFill`: the save keeps the file's fill when the model has none.
	if (itemId === NONE) return { schemeColor: '', noFill: true };
	if (!itemId.startsWith(PREFIX)) return undefined;
	const pick = resolveColourGalleryPick(itemId.slice(PREFIX.length), ctx, action);
	if (!pick || pick.ref?.lumMod !== undefined || pick.ref?.lumOff !== undefined) return undefined;
	return pick.ref ? { schemeColor: pick.ref.scheme } : { schemeColor: '', color: pick.hex };
}

/** `element` with its table fill replaced. */
export function withTableBackground(
	element: TablePptxElement,
	tableFill: ParsedTableStyleFill,
): RibbonGalleryApplyResult | null {
	const data = element.tableData;
	const patch: Partial<TablePptxElement> = data ? { tableData: { ...data, tableFill } } : {};
	return data ? { kind: 'element', elementId: element.id, patch } : null;
}
