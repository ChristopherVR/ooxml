import type { VisioDocument, VisioLayer, VisioPage, VisioShape } from '../model';
import { getVisioPageLayers } from '../parser';
import { layersHideShape } from '../visibility';

/**
 * What a drawing is written for. `screen` is what the page shows, also in an SVG file; `picture` a
 * PNG; `print` paper and PDF.
 */
export type VisioOutput = 'screen' | 'picture' | 'print';

/**
 * A copy of `document` with the shapes of the pages at `indices`, and of their background pages, hidden or
 * shown as Visio 16 does in `output` (`print-flags-native.md`):
 *
 * - A shape is printed while any of its layers prints. The layers of a group leave out only what it
 *   draws itself, and each member follows its own.
 * - `NonPrinting` leaves out the shape, and the members of a group with it.
 * - A picture leaves out what is not printed and what the screen does not show. Paper and PDF have
 *   the shapes that only their layers hide.
 *
 * The input is not changed, and what stays the same is shared with it. Expects a document that
 * `assertViewableDocument` accepts.
 */
export function visioOutputDocument(
	document: VisioDocument,
	indices: readonly number[],
	output: VisioOutput,
): VisioDocument {
	if (output === 'screen') return document;
	const written = new Map<VisioPage, VisioPage>();
	for (const index of indices)
		for (const page of getVisioPageLayers(document, document.pages[index]!.id))
			if (!written.has(page)) written.set(page, outputPage(page, output));
	return { ...document, pages: document.pages.map((page) => written.get(page) ?? page) };
}

function outputPage(page: VisioPage, output: VisioOutput): VisioPage {
	const layers = new Map<string, VisioLayer>();
	// The first row counts where an ID is there twice, as in the parser.
	for (const layer of page.layers ?? []) if (!layers.has(layer.id)) layers.set(layer.id, layer);
	const shapes = (items: readonly VisioShape[]): VisioShape[] =>
		items.map((shape) => {
			const children = shapes(shape.children);
			const saved = shape.visibility;
			const byLayers = shape.hidden && saved?.layerHidden && !saved.guide && saved.noShow === false;
			const shown = !shape.hidden || (byLayers && output === 'print');
			const unprinted = layersHideShape(
				(shape.layerIds ?? []).map((id) => layers.get(id)?.printable),
			);
			const never = saved?.nonPrinting === true;
			return {
				...shape,
				children,
				hidden: !shown || unprinted || never,
				visibility: {
					guide: false,
					layerPrintSummary: 'unknown',
					...saved,
					// Hidden by its layers alone, a group still shows its members (`visioHidesMembers`).
					layerHidden: !never && (shown ? unprinted : !!saved?.layerHidden),
					...(shown && { noShow: false }),
				},
			};
		});
	return { ...page, shapes: shapes(page.shapes) };
}
