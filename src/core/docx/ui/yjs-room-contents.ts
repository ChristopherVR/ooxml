// Whether a room has everything that a document had, asked by somebody who was in a room with it.
// Every piece of a Yjs document says which editor wrote it and as which of its pieces, and a deleted
// one is known to be so. This needs no comparison of the text, and what others changed in it since
// does not matter.
import type { Node } from 'prosemirror-model';
import * as Y from 'yjs';
import type { CollabSession } from '../../collab/index';
import type { Comment } from '../model';
import { WordYjsCollaboration } from './yjs-collaboration';

type Room = Pick<CollabSession, 'doc'>;

/** How far the writing of each editor goes, and what was deleted of it. */
export type WordRoomContents = Y.Snapshot;

/** What the room has now, for {@link wordRoomHasAll} later. */
export const wordRoomContents = ({ doc }: Room): WordRoomContents => Y.snapshot(doc);

/** Whether the room has got all of `contents`, even if some of it was deleted there since. */
export function wordRoomHasAll(room: Room, contents: WordRoomContents): boolean {
	const now = wordRoomContents(room);
	return (
		[...contents.sv].every(([client, clock]) => (now.sv.get(client) ?? 0) >= clock) &&
		// Nothing more is deleted with what was deleted then.
		Y.equalDeleteSets(now.ds, Y.mergeDeleteSets([now.ds, contents.ds]))
	);
}

/** Whether somebody put a document in the room. */
export const wordRoomStarted = ({ doc }: Room): boolean =>
	doc.getMap('docx:identity').has('documentId');

/**
 * A document and its comments as a room gives them back that somebody starts with them. It is not
 * always what they were: a room adds the page setup of a new document, for one.
 */
export function asFromRoom(
	initial: Node,
	initialComments: readonly Comment[],
): { doc: Node; comments: Comment[] } {
	const doc = new Y.Doc();
	const session = { doc, clientId: doc.clientID, synced: true, canWrite: () => true };
	try {
		const room = new WordYjsCollaboration(session as unknown as CollabSession, initial, {
			documentId: 'own',
			initializeIfEmpty: true,
			initialComments,
		});
		try {
			return { doc: room.state(initial.type.schema).doc, comments: room.comments.all() };
		} finally {
			room.destroy();
		}
	} finally {
		doc.destroy();
	}
}
