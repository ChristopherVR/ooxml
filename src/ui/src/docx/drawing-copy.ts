// Shapes, text boxes, charts and linked pictures through the clipboard. The clipboard only names a
// drawing that was copied on this page: its model is kept with the copy (`copied-parts.ts`), so that
// no markup of another page is ever read as one. `drawing-paste.ts` makes a new drawing of it.
import type { InlineImage } from 'ooxml-core/docx';
import { inlineNodeRun, isModelledDrawing } from 'ooxml-core/docx/ui';
import type { Node } from 'prosemirror-model';
import { newToken, type CopiedParts } from './copied-parts';

/** The place in the relationship id of a pasted placeholder that a picture's own id has. */
export const DRAWING = 'drawing';

/** What the images are that `value` shows at any depth, by their part; `stamp` keeps and names one. */
export function picturesIn(
	value: unknown,
	stamp: (partName: string) => string | undefined,
	found = new Map<string, string>(),
): Map<string, string> {
	if (typeof value !== 'object' || value === null) return found;
	const { partName, contentType } = value as Partial<InlineImage>;
	if (typeof partName === 'string' && partName && typeof contentType === 'string') {
		const mark = stamp(partName);
		if (mark) found.set(partName, mark);
	}
	for (const item of Object.values(value)) picturesIn(item, stamp, found);
	return found;
}

/**
 * The relationship id that a copy of `node` has on the clipboard, or undefined for a picture, which
 * has one. `stamp` keeps the image of a part for the paste and names it.
 */
export function copyDrawing(
	node: Node,
	{ drawings, source, home }: CopiedParts,
	stamp: (partName: string) => string | undefined,
): string | undefined {
	const image = inlineNodeRun(node)?.image;
	if (!image || !isModelledDrawing(image)) return undefined;
	const token = newToken();
	const texts = ({
		textBoxContent,
		shape,
	}: Pick<InlineImage, 'textBoxContent' | 'shape'>): unknown[] => [
		textBoxContent,
		...(shape?.groupChildren ?? []).map(texts),
	];
	drawings.set(token, {
		image,
		pictures: picturesIn(texts(image), stamp),
		source,
		node,
		...(home && { home }),
	});
	return `${DRAWING}#${token}`;
}
