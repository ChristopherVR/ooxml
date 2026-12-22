// Inserting a building block whole: the pictures, links, notes and comments its part of the file
// keeps beside it get places of their own in this document. Loaded for an entry that has any.
import {
	readGlossaryEntryContent,
	type DocumentModel,
	type GlossaryEntry,
	type GlossaryEntryContent,
	type PendingMediaPart,
	type PlacedGlossaryEntry,
} from 'ooxml-core/docx';
import {
	commentThreadsFromDoc,
	isSharedDocument,
	notePartsJson,
	NotePartsStep,
	restoreNoteParts,
	setCommentThreads,
	sharedNoteId,
} from 'ooxml-core/docx/ui';
import type { Transaction } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { nextNoteId } from './note-commands';

export interface GlossaryPartsHost {
	model(): DocumentModel;
	loadedModel?(): DocumentModel | undefined;
	/** The body's editor: a header, footer or note has neither notes nor comments. */
	bodyView?(): EditorView | undefined;
	recordsChanges?(): boolean;
	newMediaPartName(contentType: string): string;
	stage(partName: string, part: PendingMediaPart): void;
}

/** What `entry` has beside its text, or undefined when it cannot be read: it then goes in without. */
export async function entryContent(
	host: GlossaryPartsHost,
	entry: GlossaryEntry,
): Promise<GlossaryEntryContent | undefined> {
	const loaded = host.loadedModel?.();
	return loaded && readGlossaryEntryContent(loaded, entry).catch(() => undefined);
}

let comments = 0;

/** A copy of the entry for `view`, whose blocks have ids that begin with `prefix`. */
export function placeEntry(
	view: EditorView,
	host: GlossaryPartsHost,
	content: GlossaryEntryContent,
	prefix: string,
): PlacedGlossaryEntry {
	const { state } = view;
	const model = host.model();
	const inBody = view === host.bodyView?.();
	const shared = isSharedDocument(state);
	const parts = restoreNoteParts(state.doc.attrs.noteParts, model);
	const special = Object.values(model.footnoteSeparators ?? {}).flatMap((note) =>
		note ? [note.id] : [],
	);
	const used = {
		footnote: [...(parts.footnotes ?? []).map((note) => note.id), ...special],
		endnote: (parts.endnotes ?? []).map((note) => note.id),
	};
	// A room keeps its threads outside the document, and a comment list changed in the same step
	// would keep the text from being recorded as a tracked change.
	const takesComments =
		inBody && !shared && !host.recordsChanges?.() && commentThreadsFromDoc(state.doc) !== undefined;
	return content.place({
		prefix,
		newPartName: host.newMediaPartName,
		newNoteId: inBody
			? (kind) => {
					const id = shared ? sharedNoteId(used[kind]) : nextNoteId(undefined, used[kind]);
					used[kind].push(id);
					return id;
				}
			: undefined,
		newCommentId: takesComments
			? () => `dve-comment-block-${Date.now().toString(36)}-${++comments}`
			: undefined,
	});
}

/** Puts what goes beside the blocks of `placed` in the document, in the step that inserts them. */
export function addEntryParts(
	tr: Transaction,
	host: GlossaryPartsHost,
	{ footnotes, endnotes, comments: threads, media }: PlacedGlossaryEntry,
): void {
	for (const { partName, ...part } of media) host.stage(partName, part);
	if (footnotes.length || endnotes.length) {
		const parts = restoreNoteParts(tr.doc.attrs.noteParts, host.model());
		tr.step(
			new NotePartsStep(
				notePartsJson({
					footnotes: [...(parts.footnotes ?? []), ...footnotes],
					endnotes: [...(parts.endnotes ?? []), ...endnotes],
				}),
			),
		);
	}
	if (threads.length) setCommentThreads(tr, [...(commentThreadsFromDoc(tr.doc) ?? []), ...threads]);
}
