// The paste of a copied shape, text box, chart or linked picture (`drawing-copy.ts`): a new drawing
// built from its model (`ooxml-core`'s `drawingCopy`), or why there is none. Loaded with the first
// copy of one.
import { withoutPictureImageLayer, type DocumentModel, type InlineImage } from 'ooxml-core/docx';
import { drawingCopy, inlineRunFormattingAttrs, runToInlineNodes } from 'ooxml-core/docx/ui';
import type { Node } from 'prosemirror-model';
import type { EditorView } from 'prosemirror-view';
import type { CopiedDrawing } from './drawing-copy';
import { entryCopyOptions } from './glossary-copy';
import { knownLists } from './known-lists';
import { schema } from './schema';

const page = crypto.getRandomValues(new Uint32Array(2)).join('-');
let serial = 0;

export interface DrawingTarget {
	view: EditorView;
	model: DocumentModel;
	source: object;
	/** Whether this document has the image `mark` as `partName`. */
	has(partName: string, mark: string | undefined): boolean;
	/** Brings the copied image `mark` into this document; its part, or undefined. */
	bring(partName: string, contentType: string, mark: string): string | undefined;
}

/** A picture inside a pasted text box as the document can show and save it, or undefined. */
function adoptPicture(
	image: InlineImage,
	mark: string | undefined,
	{ has, bring }: DrawingTarget,
): InlineImage | undefined {
	const { sourcePartName: _source, svgPartName: _svg, payload, pictureFill, ...picture } = image;
	const { partName, contentType } = image;
	// Ink has no part; the others need the parts they name.
	if (!partName) return image.ink ? { ...image, relId: '' } : undefined;
	if (has(partName, mark)) return { ...image, relId: '' };
	const next = mark && !payload ? bring(partName, contentType, mark) : undefined;
	return next === undefined
		? undefined
		: {
				...picture,
				relId: '',
				partName: next,
				...(pictureFill && { pictureFill: withoutPictureImageLayer(pictureFill) }),
			};
}

/**
 * The pasted `drawing` in place of the placeholder `node`; `unknown` when it was not copied here, and
 * `unwritable` when saving could not write it whole.
 */
export function pastedDrawing(
	node: Node,
	drawing: CopiedDrawing | undefined,
	target: DrawingTarget,
): Node | 'unknown' | 'unwritable' {
	if (!drawing) return 'unknown';
	const { view, model } = target;
	const image = drawingCopy(drawing.image, `paste-${page}-${++serial}-`, {
		...entryCopyOptions(view, model, false, () => {}),
		// A list of another document is not the one that has its number here.
		keepLists: drawing.source === target.source && knownLists(model, view.state.doc),
		picture: (held) => adoptPicture(held, drawing.pictures.get(held.partName), target),
	});
	const made = image && runToInlineNodes({ text: '', image }, schema)[0];
	if (!made) return 'unwritable';
	// The run around the drawing is what the clipboard says, with the comments on it.
	const run = Object.fromEntries(
		['format', ...Object.keys(inlineRunFormattingAttrs)].map((key) => [key, node.attrs[key]]),
	);
	return made.type.create({ ...made.attrs, ...run }, null, node.marks);
}
