// Joining a room replaces the document that was open with the one of the room. Who had changed it
// before is told, unless the room has the changes too. Part of the collaboration stack.
import { CHANGES_REPLACED_MESSAGE } from 'ooxml-core/collab';
import type { Comment } from 'ooxml-core/docx';
import { wordRoomHasAll } from 'ooxml-core/docx/ui';
import type { Node } from 'prosemirror-model';
import type { EditorCore } from './editor-core';
import { reportLeftOut } from './left-out-notice';
import { modelToDoc } from './model-adapter';

/** What the editor showed: the text and its comments. */
interface Shown {
	readonly doc: Node;
	readonly comments: readonly Comment[] | undefined;
}

/** The texts in what a document keeps as JSON, such as its headers. */
function textsIn(json: string): string[] {
	const texts: string[] = [];
	JSON.parse(json, (key, value: unknown) => {
		if (key === 'text') texts.push(String(value));
		return value;
	});
	return texts.sort();
}

/** What people wrote in it, to compare: ids and the numbers of lists are others in a room. */
function written({ doc, comments = [] }: Shown): unknown {
	const { sectionParts, noteParts } = doc.attrs as Record<string, string | null>;
	try {
		return JSON.stringify(
			[
				doc.content,
				textsIn(sectionParts ?? '[]'),
				textsIn(noteParts ?? '[]'),
				comments.map(({ text }) => text).sort(),
			],
			(key, value: unknown) =>
				key === 'id' || key === 'numId' || value === null || value === false ? undefined : value,
		);
	} catch {
		// A room can hold what JSON cannot. That is not the same as anything.
		return {};
	}
}

/** Whether what was open is the file as it was opened, or what a room has that was left. */
function isElsewhere(core: EditorCore, revision: number, open: Shown): boolean {
	const { kept, collab } = core;
	if (!kept || (kept.room && !wordRoomHasAll(collab.yjs!.session, kept.room))) return false;
	if (kept.revision === revision) return true;
	const { model } = kept;
	// Changed and changed back.
	return written(open) === written({ doc: modelToDoc(model), comments: model.comments });
}

/**
 * Says after joining that the changes in what was open, as of `revision`, are not in the document
 * shown now, if so.
 */
export function reportReplacedChanges(
	core: EditorCore,
	{ revision, ...before }: Shown & { readonly revision: number },
): void {
	const { yjs } = core.collab;
	if (!yjs || !core.view) return;
	if (isElsewhere(core, revision, before)) return;
	const comments = yjs.sharedComments ? yjs.comments.all() : before.comments;
	if (written(before) !== written({ doc: core.view.state.doc, comments }))
		reportLeftOut(core, [CHANGES_REPLACED_MESSAGE]);
}
