// Whether other people edit the document too. A count of what is there ("the next free id") then
// names two different things when two of them insert at once, so new ids are drawn at random.
import type { EditorState } from 'prosemirror-state';
import { idInRange, randomIdSource } from '../../opc/reproducible';
import { MAX_NOTE_ID } from '../number-note-ids';

/** In the spec of the plugin that shares the document (Yjs room or step session). */
export const SHARED_DOCUMENT = { sharesDocument: true } as const;

export const isSharedDocument = (state: EditorState): boolean =>
	state.plugins.some((plugin) => plugin.spec.sharesDocument === true);

/**
 * A note id for a shared document: a random one of the ids that Word accepts and `used` does not
 * hold, so that an editor of any version can save it. Two people who each add a note while apart
 * draw the same id about once in 32,766 pairs; one of the two notes is then lost, since nothing
 * tells whose of the two references is whose.
 */
export function sharedNoteId(used: Iterable<string>): string {
	const taken = new Set(used);
	// 1 is the continuation separator in some files.
	let id = idInRange(randomIdSource, 2, MAX_NOTE_ID);
	for (let tries = 2; taken.has(String(id)) && tries < MAX_NOTE_ID; tries++)
		id = id === MAX_NOTE_ID ? 2 : id + 1;
	if (taken.has(String(id))) throw new Error(`The document has more than ${MAX_NOTE_ID} notes.`);
	return String(id);
}

/** On a transaction that puts more blocks in than it moves: the ids of those it moves. */
export const MOVED_BLOCKS_META = 'dve-moved-blocks';
