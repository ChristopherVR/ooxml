/**
 * Table Layout > Alignment > Cell Margins: Normal, None, Narrow and Wide, written as
 * `a:tcPr/@marL`, `@marR`, `@marT` and `@marB` on the selected cells, or on every cell when the
 * table frame is selected.
 *
 * Normal removes the four attributes, so the cells fall back to the schema defaults (0.1 inch
 * left and right, 0.05 inch top and bottom). Microsoft confirms Narrow is 0.05 inch on every
 * side (OfficeDev/office-fluent-ui-command-identifiers#17). Measured on PowerPoint 16 build
 * 20625, Wide saves 137160 EMU (0.15 inch) on every side and Narrow only marL and marR, the
 * top and bottom default being 0.05 inch already. Custom stays in the Inspector.
 *
 * @module render/ribbon-galleries/table-cell-margins-gallery
 */
import type { PptxTableCellStyle } from 'ooxml-core/pptx';

import type { RibbonGalleryModule } from './gallery-module';
import type { RibbonGalleryContext } from './gallery-types';
import { styleCells } from './table-layout-ops';

/** 0.05, 0.1 and 0.15 inch in CSS px at 96 dpi; a cell margin is stored in px. */
const TWENTIETH_INCH = 4.8;
const TENTH_INCH = 9.6;
const WIDE_INCH = 14.4;

type Margins = Required<
	Pick<PptxTableCellStyle, 'marginLeft' | 'marginRight' | 'marginTop' | 'marginBottom'>
>;

interface Entry {
	id: 'normal' | 'none' | 'narrow' | 'wide';
	label: string;
	/** Undefined clears the attributes (the schema defaults). */
	margins: Margins | undefined;
}

const all = (value: number): Margins => ({
	marginLeft: value,
	marginRight: value,
	marginTop: value,
	marginBottom: value,
});

const ENTRIES: readonly Entry[] = [
	{ id: 'normal', label: 'Normal', margins: undefined },
	{ id: 'none', label: 'None', margins: all(0) },
	{ id: 'narrow', label: 'Narrow', margins: all(TWENTIETH_INCH) },
	{ id: 'wide', label: 'Wide', margins: all(WIDE_INCH) },
];

const KEYS = ['marginLeft', 'marginRight', 'marginTop', 'marginBottom'] as const;

/** The schema defaults of an omitted `a:tcPr` margin attribute. */
const DEFAULTS: Margins = {
	marginLeft: TENTH_INCH,
	marginRight: TENTH_INCH,
	marginTop: TWENTIETH_INCH,
	marginBottom: TWENTIETH_INCH,
};

/** A fixed tile: an outer cell and the text box its margins leave; never user text. */
function tile(entry: Entry): string {
	const inset = entry.id === 'none' ? 2 : entry.id === 'narrow' ? 4 : entry.id === 'wide' ? 8 : 6;
	const insetY = entry.id === 'normal' ? 4 : inset;
	return `<svg xmlns="http://www.w3.org/2000/svg" width="36" height="30" viewBox="0 0 36 30" role="img" aria-hidden="true"><rect x="1.5" y="1.5" width="33" height="27" fill="none" stroke="currentColor"/><rect x="${1.5 + inset}" y="${1.5 + insetY}" width="${33 - 2 * inset}" height="${27 - 2 * insetY}" fill="currentColor" opacity="0.35"/></svg>`;
}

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

function matches(entry: Entry, style: PptxTableCellStyle | undefined): boolean {
	return KEYS.every(
		(key) => Math.abs((style?.[key] ?? DEFAULTS[key]) - (entry.margins ?? DEFAULTS)[key]) < 0.01,
	);
}

export const TABLE_CELL_MARGINS_GALLERY: RibbonGalleryModule = {
	build(ctx) {
		const style = currentStyle(ctx);
		return {
			id: 'tableCellMargins',
			labelKey: 'pptx.gallery.tableLayout.cellMargins',
			label: 'Cell Margins',
			disabled: ctx.element?.type !== 'table',
			sections: [
				{
					id: 'margins',
					columns: 4,
					tileWidth: 36,
					tileHeight: 30,
					items: ENTRIES.map((entry) => ({
						id: entry.id,
						labelKey: `pptx.gallery.tableLayout.margins.${entry.id}`,
						label: entry.label,
						previewSvg: tile(entry),
						applied: matches(entry, style),
					})),
				},
			],
		};
	},
	apply(itemId, ctx) {
		const element = ctx.element;
		const entry = ENTRIES.find((candidate) => candidate.id === itemId);
		if (element?.type !== 'table' || !entry) {
			return null;
		}
		const cells = ctx.selectedTableCells ?? [];
		return entry.margins
			? styleCells(element, cells, entry.margins)
			: styleCells(element, cells, {}, [...KEYS]);
	},
};
