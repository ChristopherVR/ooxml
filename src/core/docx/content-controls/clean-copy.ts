// What a copied paragraph may not share with the one it copies: bookmarks and editable ranges (a
// name or range stands once in a document), comment anchors, note ids, field identities, drawing
// ids and the control and block ids of a text box in it.
import { mapStoryBlocks } from '../cell-blocks';
import type { InlineImage } from '../inline-model';
import { mapMergeTextBoxes } from '../mail-merge/text-boxes';
import type { Paragraph, TextRun } from '../model';
import { freshControls, type CopyEnvironment } from './environment';

export interface CleanCopyEnvironment extends CopyEnvironment {
	rekey(id: string): string;
	/** The id of a copy of a note; undefined drops the reference. */
	copyNote(reference: NonNullable<TextRun['noteReference']>): string | undefined;
	/** The comments that stay on the copy, for the caller to give new ids (none without it). */
	comments?: ReadonlySet<string>;
}

function ownImage(image: InlineImage): InlineImage {
	const { drawingId: _id, drawingName: _name, ...rest } = image;
	return rest;
}

export function cleanCopy(paragraph: Paragraph, env: CleanCopyEnvironment): Paragraph {
	const { bookmarks: _b, bookmarkAnchors: _a, permissions: _p, ...rest } = paragraph;
	const runs = paragraph.runs.flatMap((source): TextRun[] => {
		const { commentIds: held, fieldInstanceId, ...kept } = source;
		const commentIds = held?.filter((id) => env.comments?.has(id));
		// A zero-width comment anchor is nothing without its comment.
		if (held && !commentIds?.length && Object.keys(kept).length === 1 && !kept.text) return [];
		const run: TextRun = {
			...kept,
			...(commentIds?.length && { commentIds }),
			...(fieldInstanceId !== undefined && { fieldInstanceId: env.rekey(fieldInstanceId) }),
			...(kept.image && { image: ownImage(kept.image) }),
		};
		if (!run.noteReference) return [run];
		const id = env.copyNote(run.noteReference);
		return id === undefined ? [] : [{ ...run, noteReference: { ...run.noteReference, id } }];
	});
	// A comment is on the text of the body, not on that of a text box in it.
	const { comments: _comments, ...inBox } = env;
	return mapMergeTextBoxes({ ...rest, runs: runs.length ? runs : [{ text: '' }] }, (blocks) =>
		freshControls(
			mapStoryBlocks(
				blocks,
				(inner) => ({ ...cleanCopy(inner, inBox), id: env.rekey(inner.id) }),
				env.rekey,
			),
			env,
			() => false,
		),
	);
}

/** Whether a new drawing can be written from the model; the rest lives only in its source XML. */
export function writable(image: InlineImage): boolean {
	if (image.sourceXml) return true;
	if (image.vmlFloat || image.vmlPicture || image.legacyInk || image.horizontalRule) return false;
	if (image.payload?.kind === 'officePackage') return false;
	return (
		!image.unsupported ||
		Boolean(image.shape || image.chart || image.diagram || image.ink || image.textBoxEditable)
	);
}

export const copyableDrawings = (paragraph: Paragraph): boolean =>
	paragraph.runs.every((run) => !run.image || writable(run.image));
