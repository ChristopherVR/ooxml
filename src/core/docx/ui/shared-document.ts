// Whether other people edit the document too. A count of what is there ("the next free id") then
// names two different things when two of them insert at once, so new ids are drawn at random.
import type { EditorState } from 'prosemirror-state';
import { freshControlId } from '../content-control-model';

/** In the spec of the plugin that shares the document (Yjs room or step session). */
export const SHARED_DOCUMENT = { sharesDocument: true } as const;

export const isSharedDocument = (state: EditorState): boolean =>
	state.plugins.some((plugin) => plugin.spec.sharesDocument === true);

/** A note id for a shared document. A save renumbers it, since Word takes none above 32767. */
export const sharedNoteId = (): string => freshControlId(new Set());
