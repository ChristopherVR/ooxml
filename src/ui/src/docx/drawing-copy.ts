// Shapes, text boxes, charts and linked pictures through the clipboard. The clipboard only names a
// drawing that was copied on this page: its model is kept here, so that no markup of another page
// is ever read as one. `drawing-paste.ts` makes a new drawing of it.
import type { InlineImage } from 'ooxml-core/docx';
import { inlineNodeRun, isModelledDrawing } from 'ooxml-core/docx/ui';
import type { Node } from 'prosemirror-model';

export interface CopiedDrawing {
	image: InlineImage;
	/** What stands for the document it was copied from. */
	source: object;
	/** What the images of the pictures in it are, by their part. */
	pictures: ReadonlyMap<string, string>;
}

/** The place in the relationship id of a pasted placeholder that a picture's own id has. */
export const DRAWING = 'drawing';

/** The drawings of the last copy made on this page. */
const copied = new Map<string, CopiedDrawing>();
const page = crypto.getRandomValues(new Uint32Array(2)).join('-');
let serial = 0;

export const forgetCopiedDrawings = (): void => copied.clear();

/** Every part of an image that the drawing shows, at any depth. */
function pictureParts(value: unknown, found = new Set<string>()): Set<string> {
	if (typeof value !== 'object' || value === null) return found;
	const { partName, contentType } = value as Partial<InlineImage>;
	if (typeof partName === 'string' && partName && typeof contentType === 'string')
		found.add(partName);
	for (const item of Object.values(value)) pictureParts(item, found);
	return found;
}

/**
 * The relationship id that a copy of `node` has on the clipboard, or undefined for a picture, which
 * has one. `stamp` keeps the image of a part for the paste and names it.
 */
export function copyDrawing(
	node: Node,
	source: object,
	stamp: (partName: string) => string | undefined,
): string | undefined {
	const image = inlineNodeRun(node)?.image;
	if (!image || !isModelledDrawing(image)) return undefined;
	const pictures = new Map<string, string>();
	for (const partName of pictureParts(image.textBoxContent)) {
		const mark = stamp(partName);
		if (mark) pictures.set(partName, mark);
	}
	const token = `${page}-${++serial}`;
	copied.set(token, { image, source, pictures });
	void loadDrawingPaste();
	return `${DRAWING}#${token}`;
}

type DrawingPaste = typeof import('./drawing-paste');
let paste: DrawingPaste | undefined;
let loading: Promise<DrawingPaste | undefined> | undefined;

/** The code that pastes a drawing, loaded with the first copy of one. */
export const drawingPaste = (): DrawingPaste | undefined => paste;
export const loadDrawingPaste = (): Promise<DrawingPaste | undefined> =>
	(loading ??= import('./drawing-paste').then(
		(tools) => (paste = tools),
		// Offline: the next copy tries again.
		() => (loading = undefined),
	));

/** What was copied as `node`, when that was on this page and is the last copy. */
export const copiedDrawing = (node: Node): CopiedDrawing | undefined =>
	copied.get(String(node.attrs.relId).slice(DRAWING.length + 1));
