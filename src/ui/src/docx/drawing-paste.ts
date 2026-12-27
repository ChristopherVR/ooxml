// The paste of a copied shape, text box, chart or linked picture (`drawing-copy.ts`): a new drawing
// built from its model (`ooxml-core`'s `drawingCopy`), or why there is none. Loaded with the first
// copy of one.
import { withoutPictureImageLayer, type DocumentModel, type InlineImage } from 'ooxml-core/docx';
import {
	drawingCopy,
	inlineNodeRun,
	inlineRunFormattingAttrs,
	isRepeatable,
	runToInlineNodes,
	type PastedReferences,
} from 'ooxml-core/docx/ui';
import type { Node } from 'prosemirror-model';
import type { EditorView } from 'prosemirror-view';
import { newToken, type CopiedDrawing } from './copied-parts';
import { entryCopyOptions } from './glossary-copy';
import { schema } from './schema';

/** The pictures of the document that a paste goes into. */
export interface PasteMedia {
	/** Whether this document has the image `mark` as `partName`. */
	has(partName: string, mark: string | undefined): boolean;
	/** Brings the copied image `mark` into this document; its part, or undefined. */
	bring(partName: string, contentType: string, mark: string): string | undefined;
}
export interface DrawingTarget extends PasteMedia {
	view: EditorView;
	model: DocumentModel;
	/** What stands for the document (`CopiedParts.source`). */
	source: object;
	/** What the text of the drawing names; undefined when nobody knows where that comes from. */
	references: PastedReferences | undefined;
}

/** A picture inside pasted text as the document can show and save it, or undefined. */
export function adoptPicture(
	image: InlineImage,
	mark: string | undefined,
	{ has, bring }: PasteMedia,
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

/** Whether `drawing` is SmartArt that was cut here: its parts can go back, but not serve two drawings. */
function isCutSmartArt({ image, source, home }: CopiedDrawing, target: DrawingTarget): boolean {
	const { doc, plugins } = target.view.state;
	const part = image.diagram?.parts.data?.partName;
	if (!part || source !== target.source || home !== plugins) return false;
	let held = false;
	doc.descendants((node) => {
		held ||= inlineNodeRun(node)?.image?.diagram?.parts.data?.partName === part;
		return !held;
	});
	return !held;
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
	const { view, model, references, source } = target;
	// The file of this document has the markup of what only that describes.
	const inFile =
		(drawing.source === source && isRepeatable(drawing.image)) || isCutSmartArt(drawing, target);
	const copy = drawingCopy(drawing.image, `paste-${newToken()}-`, {
		...entryCopyOptions(view, model, false, () => {}),
		...(references && { style: references.style, list: references.list }),
		picture: (held) => adoptPicture(held, drawing.pictures.get(held.partName), target),
	});
	const image = copy ?? (inFile ? drawing.image : undefined);
	const made = image && runToInlineNodes({ text: '', image }, schema)[0];
	if (!made) return 'unwritable';
	// The run around the drawing is what the clipboard says, with the comments on it.
	const run = Object.fromEntries(
		['format', ...Object.keys(inlineRunFormattingAttrs)].map((key) => [key, node.attrs[key]]),
	);
	return made.type.create({ ...made.attrs, ...run }, null, node.marks);
}
