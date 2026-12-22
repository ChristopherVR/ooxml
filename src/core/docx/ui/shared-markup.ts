// Some fields of the model are markup that saving copies as it is, with the relationships it names:
// a comment brought in by a comparison, for one. The editor sets them when it reads a file. In a
// shared document a co-author's editor can set them too, so before a document that was shared is
// saved, exported or handed to the host, only the markup known from the user's own document stays.
// The shared document itself is not changed: everybody goes on seeing what they saw.
import type { Comment, DocumentModel } from '../model';

/** The markup of a document from before it was shared (`ownMarkup`). */
export type OwnMarkup = ReadonlySet<string>;

const markupOfComment = ({ contentXml, contentRelationships }: Comment): string | undefined =>
	contentXml === undefined && contentRelationships === undefined
		? undefined
		: JSON.stringify(['comment', contentXml, contentRelationships]);

/** The markup in `models`, the user's own document: as it was read, and as it is now. */
export function ownMarkup(...models: readonly (Partial<DocumentModel> | undefined)[]): OwnMarkup {
	const own = new Set<string>();
	for (const model of models)
		for (const comment of model?.comments ?? []) {
			const markup = markupOfComment(comment);
			if (markup) own.add(markup);
		}
	return own;
}

/** A comment without markup that is not from `own`: its text is written instead. */
function checkedComment(comment: Comment, own: OwnMarkup): Comment {
	const markup = markupOfComment(comment);
	if (!markup || own.has(markup)) return comment;
	const { contentXml: _xml, contentRelationships: _relationships, ...modeled } = comment;
	return modeled;
}

/** `model` with no markup to be copied that is not from `own`; the same model when it has none. */
export function withOwnMarkup(model: DocumentModel, own: OwnMarkup): DocumentModel {
	const comments = model.comments?.map((comment) => checkedComment(comment, own));
	return comments?.some((comment, index) => comment !== model.comments![index])
		? { ...model, comments }
		: model;
}
