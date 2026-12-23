// Shapes, text boxes, charts and linked pictures through the clipboard. The clipboard only names a drawing that was
// copied on this page: its model is kept here, so that no markup of another page is ever read as
// one. A paste builds a new drawing from it (`ooxml-core`'s `drawingCopy`), or says why it cannot.
import type { DocumentModel, InlineImage } from 'ooxml-core/docx';
import {
	drawingCopy,
	inlineNodeRun,
	inlineRunFormattingAttrs,
	isModelledDrawing,
	runToInlineNodes,
} from 'ooxml-core/docx/ui';
import type { Node } from 'prosemirror-model';
import type { EditorView } from 'prosemirror-view';
import { entryCopyOptions } from './glossary-copy';
import { knownLists } from './known-lists';
import { schema } from './schema';

interface CopiedDrawing {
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
	return `${DRAWING}#${token}`;
}

export interface DrawingTarget {
	view: EditorView;
	model: DocumentModel;
	source: object;
	/** The picture `image` as this document can show and save it. */
	picture(image: InlineImage, mark: string | undefined): InlineImage | undefined;
}

/**
 * The pasted drawing in place of the placeholder `node`; `unknown` when it was not copied here, and
 * `unwritable` when saving could not write it whole.
 */
export function pastedDrawing(node: Node, target: DrawingTarget): Node | 'unknown' | 'unwritable' {
	const token = String(node.attrs.relId).slice(DRAWING.length + 1);
	const drawing = copied.get(token);
	if (!drawing) return 'unknown';
	const { view, model } = target;
	const image = drawingCopy(drawing.image, `paste-${page}-${++serial}-`, {
		...entryCopyOptions(view, model, false, () => {}),
		// A list of another document is not the one that has its number here.
		keepLists: drawing.source === target.source && knownLists(model, view.state.doc),
		picture: (held) => target.picture(held, drawing.pictures.get(held.partName)),
	});
	const made = image && runToInlineNodes({ text: '', image }, schema)[0];
	if (!made) return 'unwritable';
	// The run around the drawing is what the clipboard says, with the comments on it.
	const run = Object.fromEntries(
		['format', ...Object.keys(inlineRunFormattingAttrs)].map((key) => [key, node.attrs[key]]),
	);
	return made.type.create({ ...made.attrs, ...run }, null, node.marks);
}
