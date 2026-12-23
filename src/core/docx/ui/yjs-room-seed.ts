// What the designated creator of a room puts in it: all of the document at once, or nothing.
import type { Node } from 'prosemirror-model';
import { initProseMirrorDoc, prosemirrorToYXmlFragment } from 'y-prosemirror';
import * as Y from 'yjs';
import type { CollabSession } from '../../collab/index';
import type { Comment, PendingMediaPart } from '../model';
import { usualLayout } from './section-part-data';
import { independentCommentAnchors, seedEmptyParagraphText } from './yjs-bootstrap';
import type { WordYjsComments } from './yjs-comments';
import { LOCAL_DOCUMENT_ATTRIBUTES } from './yjs-document-attributes';
import type { WordYjsMedia } from './yjs-media';

interface EmptyRoom {
	readonly session: CollabSession;
	readonly fragment: Y.XmlFragment;
	readonly attributes: Y.Map<unknown>;
	/** Says that the room has its document: whoever finds it joins that one. */
	readonly identity: Y.Map<string>;
	readonly media: WordYjsMedia;
	readonly comments: WordYjsComments;
}

interface RoomSeed {
	readonly initial: Node;
	readonly documentId: string;
	readonly format: string;
	readonly media?: ReadonlyMap<string, PendingMediaPart> | undefined;
	readonly comments?: readonly Comment[] | undefined;
	/** Writes what others keep of the document in the room, such as its lists. */
	readonly alongside?: (() => void) | undefined;
}

/** Yjs keeps what an action wrote before it threw. In a room that was empty, all of it goes. */
function emptyAgain({ changed }: Y.Transaction): void {
	for (const [type, keys] of [...changed] as [unknown, Set<string | null>][])
		if (type instanceof Y.XmlFragment) type.delete(0, type.length);
		else if (type instanceof Y.Map) for (const key of keys) if (key !== null) type.delete(key);
}

/** Puts the document in `room` in one transaction. When something throws, the room stays empty. */
export function seedRoom(room: EmptyRoom, seed: RoomSeed, origin: unknown): void {
	const { session, fragment, attributes, identity, media, comments } = room;
	const { initial, format } = seed;
	const layout = initial.attrs.sections ? undefined : usualLayout(initial);
	const body = independentCommentAnchors(initial);
	const inline = format === 'word-yjs-v3';
	const write = () => {
		for (const [name, part] of seed.media ?? []) media.publish(name, part);
		identity.set('documentId', seed.documentId);
		identity.set('format', format);
		identity.set('comments', inline ? 'inline-relative-v1' : 'independent-v1');
		for (const comment of seed.comments ?? []) {
			comments.records.set(comment.id, { ...comment });
			if (comment.resolved !== undefined) comments.resolved.set(comment.id, comment.resolved);
		}
		for (const [key, value] of Object.entries(initial.attrs))
			if (!LOCAL_DOCUMENT_ATTRIBUTES.has(key)) attributes.set(key, value);
		if (layout) attributes.set('sections', layout);
		prosemirrorToYXmlFragment(body, fragment);
		seedEmptyParagraphText(fragment);
		if (inline) {
			const { doc, mapping } = initProseMirrorDoc(fragment, initial.type.schema);
			comments.inlineAnchors.seed(doc, mapping);
		}
		seed.alongside?.();
	};
	session.doc.transact((transaction) => {
		try {
			write();
		} catch (error) {
			emptyAgain(transaction);
			throw error;
		}
	}, origin);
}
