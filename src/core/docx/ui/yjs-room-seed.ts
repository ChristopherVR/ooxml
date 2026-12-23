// What the designated creator of a room puts in it: all of the document at once, or nothing.
import type { Node } from 'prosemirror-model';
import { initProseMirrorDoc, prosemirrorToYXmlFragment } from 'y-prosemirror';
import * as Y from 'yjs';
import type { CollabSession } from '../../collab/index';
import type { Comment, PendingMediaPart } from '../model';
import { usualLayout } from './section-part-data';
import { independentCommentAnchors, seedEmptyParagraphText } from './yjs-bootstrap';
import { WordYjsComments } from './yjs-comments';
import { LOCAL_DOCUMENT_ATTRIBUTES } from './yjs-document-attributes';
import { WordYjsMedia } from './yjs-media';

/** Writes what others keep of the document in `room`, such as its lists. */
export type WriteAlongside = (room: Pick<CollabSession, 'doc' | 'canWrite'>) => void;

interface RoomSeed {
	readonly initial: Node;
	readonly documentId: string;
	readonly format: string;
	readonly media?: ReadonlyMap<string, PendingMediaPart> | undefined;
	readonly comments?: readonly Comment[] | undefined;
	readonly alongside?: WriteAlongside | undefined;
}

function write(room: CollabSession, seed: RoomSeed): void {
	const { doc } = room;
	const { initial, format } = seed;
	const inline = format === 'word-yjs-v3';
	const fragment = doc.getXmlFragment('docx:body');
	const identity = doc.getMap('docx:identity');
	const attributes = doc.getMap('docx:attributes');
	const media = new WordYjsMedia(room);
	const comments = new WordYjsComments(
		room,
		() => true,
		() => {},
		fragment,
		(action) => action(),
	);
	for (const [name, part] of seed.media ?? []) media.publish(name, part);
	// Says that the room has its document: whoever finds it joins that one.
	identity.set('documentId', seed.documentId);
	identity.set('format', format);
	identity.set('comments', inline ? 'inline-relative-v1' : 'independent-v1');
	for (const comment of seed.comments ?? []) {
		comments.records.set(comment.id, { ...comment });
		if (comment.resolved !== undefined) comments.resolved.set(comment.id, comment.resolved);
	}
	for (const [key, value] of Object.entries(initial.attrs))
		if (!LOCAL_DOCUMENT_ATTRIBUTES.has(key)) attributes.set(key, value);
	const layout = initial.attrs.sections ? undefined : usualLayout(initial);
	if (layout) attributes.set('sections', layout);
	prosemirrorToYXmlFragment(independentCommentAnchors(initial), fragment);
	seedEmptyParagraphText(fragment);
	if (inline) {
		const content = initProseMirrorDoc(fragment, initial.type.schema);
		comments.inlineAnchors.seed(content.doc, content.mapping);
	}
	seed.alongside?.(room);
}

/**
 * Puts the document in the room of `session`. Yjs keeps what an action wrote before it threw, and to
 * delete that again would reach a room that only looked empty, as its server had not answered yet:
 * there it can delete what others have. So the document is written to a copy of the room first, and
 * goes to the room as one update. When something throws, the room gets nothing at all.
 */
export function seedRoom(session: CollabSession, seed: RoomSeed, origin: unknown): void {
	const { doc } = session;
	const copy = new Y.Doc();
	try {
		Y.applyUpdate(copy, Y.encodeStateAsUpdate(doc));
		const room = { doc: copy, clientId: copy.clientID, canWrite: () => true } as CollabSession;
		copy.transact(() => write(room, seed));
		const update = Y.encodeStateAsUpdate(copy, Y.encodeStateVector(doc));
		doc.transact((transaction) => {
			const { local } = transaction;
			Y.applyUpdate(doc, update, origin);
			// Yjs takes a transaction with an update for one of somebody else, and what a host wrote in it
			// for a sign that two editors have one client id: this editor would get another.
			transaction.local = local;
			seed.alongside?.(session);
		}, origin);
	} finally {
		copy.destroy();
	}
}
