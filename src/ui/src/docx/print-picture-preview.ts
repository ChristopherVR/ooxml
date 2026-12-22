// A picture's preview on the Print Layout pages: the picture is drawn again as the preview has it,
// over the one the layout drew, which is hidden meanwhile. The layout itself is not touched, so a
// page drawn again shows the document. Loaded with the first preview (picture-preview.ts).
import type { ThemeCatalog } from 'ooxml-core/docx';
import { paragraphFloats } from 'ooxml-core/docx/layout';
import { inlineNodeRun } from 'ooxml-core/docx/ui';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { PreviewedPicture } from './picture-paint';
import { boxOf, floatAtPosition, floatElements, place } from './print-float-locate';
import { pictureElement, type PictureUrl } from './print-picture';

export interface PrintedPages {
	element: HTMLElement;
	pictureUrl: PictureUrl;
	theme: ThemeCatalog | undefined;
}

/** The elements the picture at `pos` is drawn in; a repeated table header draws it more than once. */
function drawnPictures(pages: HTMLElement, doc: ProseMirrorNode, pos: number): HTMLElement[] {
	const float = floatAtPosition(doc, pos);
	if (float) return floatElements(pages, float.blockId, float.index);
	const $pos = doc.resolve(pos);
	let { depth } = $pos;
	while (depth > 0 && $pos.node(depth).type.name !== 'paragraph') depth--;
	const start = String(pos - $pos.start(depth));
	const block = String($pos.node(depth).attrs.id);
	return [...pages.querySelectorAll<HTMLElement>('.dve-print-picture[data-source-start]')].filter(
		(picture) =>
			picture.dataset.sourceStart === start &&
			picture.closest<HTMLElement>('.dve-print-line')?.dataset.blockId === block,
	);
}

/** Shows `preview` on the pages; undefined when they do not show the picture. */
export function paintOnPages(
	{ view, pos }: { view: { state: { doc: ProseMirrorNode } }; pos: number },
	preview: PreviewedPicture,
	pages: PrintedPages | undefined,
): (() => void) | undefined {
	const image = inlineNodeRun(preview.node)?.image;
	if (!pages || !image) return undefined;
	const undo = drawnPictures(pages.element, view.state.doc, pos).map((drawn) => {
		const box = boxOf(drawn);
		// Laid out as a float, whatever its wrapping: that gives what a picture is painted with.
		const [paint] = paragraphFloats(
			{
				type: 'paragraph',
				id: 'preview',
				runs: [
					{
						text: '',
						image: { ...image, anchored: true, widthPx: box.width, heightPx: box.height },
					},
				],
			},
			pages.theme,
		);
		if (!paint) return () => undefined;
		const shown = pictureElement(
			paint,
			(part, type) => preview.source(part, type) ?? pages.pictureUrl(part, type),
		);
		for (const name of drawn.classList) shown.classList.add(name);
		shown.classList.add('dve-print-picture-preview');
		shown.setAttribute('aria-hidden', 'true');
		place(shown, box);
		drawn.after(shown);
		drawn.style.visibility = 'hidden';
		return () => {
			shown.remove();
			drawn.style.removeProperty('visibility');
		};
	});
	return undo.length ? () => undo.forEach((step) => step()) : undefined;
}
