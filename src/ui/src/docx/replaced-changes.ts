// Joining a room replaces the document that was open with the one of the room. Who had changed it
// before is told, unless the room has the changes too. Part of the collaboration stack.
import { CHANGES_REPLACED_MESSAGE } from 'ooxml-core/collab';
import { resolveNumberingLevel, type DocumentModel } from 'ooxml-core/docx';
import { asFromRoom, sameWriting, wordRoomHasAll, type WordWriting } from 'ooxml-core/docx/ui';
import type { Node } from 'prosemirror-model';
import type { EditorCore } from './editor-core';
import { reportLeftOut } from './left-out-notice';
import { modelToDoc } from './model-adapter';
import { schema } from './schema';

/** The document that was open: what the editor showed, and its other parts. */
interface Open {
	readonly doc: Node;
	readonly model: DocumentModel;
	readonly revision: number;
}

function writing(
	{ comments = [], numberingCatalog: catalog }: DocumentModel,
	doc: Node,
): WordWriting {
	const list = (numId: number) =>
		catalog &&
		Array.from({ length: 9 }, (_, level) => resolveNumberingLevel(catalog, String(numId), level));
	return { doc, comments, list };
}

/** Whether what was open is somewhere else: as it was opened or saved, or in the room that was left. */
function isElsewhere({ kept, collab }: EditorCore, { doc, model, revision }: Open): boolean {
	if (!kept || (kept.room && !wordRoomHasAll(collab.yjs!.session, kept.room))) return false;
	// Else it can have been changed and changed back.
	return (
		kept.revision === revision ||
		sameWriting(writing(model, doc), writing(kept.model, modelToDoc(kept.model)))
	);
}

/** Whether the room says the same as what was open. */
function isInRoom({ collab, model }: EditorCore, open: Open): boolean {
	const yjs = collab.yjs!;
	const { doc } = yjs.state(schema);
	// Most changes are found without a look at the rest.
	if (doc.textContent !== open.doc.textContent) return false;
	const { comments = [] } = open.model;
	const mine = asFromRoom(open.doc, comments);
	return sameWriting(
		{ ...writing(open.model, mine.doc), comments: mine.comments },
		{
			...writing(model, doc),
			comments: yjs.sharedComments ? yjs.comments.all() : mine.comments,
		},
	);
}

/** Says after joining that the changes in what was `open` are not in the document shown now, if so. */
export function reportReplacedChanges(core: EditorCore, open: Open): void {
	if (!core.collab.yjs) return;
	try {
		if (isElsewhere(core, open) || isInRoom(core, open)) return;
	} catch {
		// Something is in the room that cannot be compared: it is not what this person wrote.
	}
	reportLeftOut(core, [CHANGES_REPLACED_MESSAGE]);
}
