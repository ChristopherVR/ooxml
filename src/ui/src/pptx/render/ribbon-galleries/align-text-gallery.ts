/**
 * Home > Paragraph > Align Text: Top, Middle and Bottom, each plain or centred (PowerPoint's
 * "Top Centered" and the like), written as `a:bodyPr/@anchor` plus `@anchorCtr` on a shape or
 * text box, and as `a:tcPr/@anchor` plus `@anchorCtr` on the selected cells (every cell when the
 * table frame is selected). It reuses the Format Shape vertical anchor (`TextStyle.vAlign`,
 * `TextStyle.anchorCenter`), so one pick is one history step and the applied mark follows it.
 *
 * @module render/ribbon-galleries/align-text-gallery
 */
import type { PptxElement, PptxTableData } from 'ooxml-core/pptx';
import { hasTextProperties } from 'ooxml-core/pptx';

import { textStylePatch } from '../inspector-helpers';
import type { RibbonGalleryModule } from './gallery-module';
import type { RibbonGalleryContext } from './gallery-types';
import { styleCells } from './table-layout-ops';

type Anchor = 'top' | 'middle' | 'bottom';

interface Entry {
	id: string;
	label: string;
	anchor: Anchor;
	centred: boolean;
}

const ENTRIES: readonly Entry[] = [
	{ id: 'top', label: 'Top', anchor: 'top', centred: false },
	{ id: 'middle', label: 'Middle', anchor: 'middle', centred: false },
	{ id: 'bottom', label: 'Bottom', anchor: 'bottom', centred: false },
	{ id: 'topCentered', label: 'Top Centered', anchor: 'top', centred: true },
	{ id: 'middleCentered', label: 'Middle Centered', anchor: 'middle', centred: true },
	{ id: 'bottomCentered', label: 'Bottom Centered', anchor: 'bottom', centred: true },
];

const BAR_Y: Record<Anchor, number> = { top: 7, middle: 13, bottom: 19 };

/** A fixed tile: a frame with two text bars at the anchor, centred or left. Catalogue only. */
function tile(entry: Entry): string {
	const y = BAR_Y[entry.anchor];
	const x = entry.centred ? 10 : 8;
	const w = entry.centred ? 16 : 20;
	const bars =
		`<rect x="${x}" y="${y}" width="${w}" height="2" fill="currentColor"/>` +
		`<rect x="${x + (entry.centred ? 3 : 0)}" y="${y + 4}" width="${w - 6}" height="2" fill="currentColor"/>`;
	return `<svg xmlns="http://www.w3.org/2000/svg" width="36" height="30" viewBox="0 0 36 30" role="img" aria-hidden="true"><rect x="4.5" y="3.5" width="27" height="23" fill="none" stroke="currentColor" opacity="0.5"/>${bars}</svg>`;
}

/** The anchor the selection shows: the first selected cell, the first cell, or the text body. */
function current(ctx: RibbonGalleryContext): { anchor: Anchor; centred: boolean } {
	const element = ctx.element;
	if (element?.type === 'table' && element.tableData) {
		const first = ctx.selectedTableCells?.[0];
		const data: PptxTableData = element.tableData;
		const cell = data.rows[first?.row ?? 0]?.cells[first?.column ?? 0];
		const anchor = cell?.style?.vAlign;
		return {
			anchor: anchor === 'middle' || anchor === 'bottom' ? anchor : 'top',
			centred: Boolean(cell?.style?.anchorCtr),
		};
	}
	const style = element && hasTextProperties(element) ? element.textStyle : undefined;
	const anchor = style?.vAlign;
	return {
		anchor: anchor === 'middle' || anchor === 'bottom' ? anchor : 'top',
		centred: Boolean(style?.anchorCenter),
	};
}

function target(ctx: RibbonGalleryContext): PptxElement | null {
	const element = ctx.element;
	return element && (element.type === 'table' || hasTextProperties(element)) ? element : null;
}

export const ALIGN_TEXT_GALLERY: RibbonGalleryModule = {
	build(ctx) {
		const now = current(ctx);
		return {
			id: 'alignText',
			labelKey: 'pptx.gallery.alignText.title',
			label: 'Align Text',
			disabled: target(ctx) === null,
			sections: [
				{
					id: 'anchor',
					columns: 3,
					tileWidth: 36,
					tileHeight: 30,
					items: ENTRIES.map((entry) => ({
						id: entry.id,
						labelKey: `pptx.gallery.alignText.${entry.id}`,
						label: entry.label,
						previewSvg: tile(entry),
						applied: entry.anchor === now.anchor && entry.centred === now.centred,
					})),
				},
			],
		};
	},
	apply(itemId, ctx) {
		const element = target(ctx);
		const entry = ENTRIES.find((candidate) => candidate.id === itemId);
		if (!element || !entry) {
			return null;
		}
		if (element.type === 'table') {
			const cells = ctx.selectedTableCells ?? [];
			return entry.centred
				? styleCells(element, cells, { vAlign: entry.anchor, anchorCtr: true })
				: styleCells(element, cells, { vAlign: entry.anchor }, ['anchorCtr']);
		}
		return {
			kind: 'element',
			elementId: element.id,
			patch: textStylePatch(element, { vAlign: entry.anchor, anchorCenter: entry.centred }),
		};
	},
};
