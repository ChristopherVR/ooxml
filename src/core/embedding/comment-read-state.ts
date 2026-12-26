/**
 * Which comments a person has read, kept by the host. A document has no place for it, so the
 * editors keep it on the device; a host with accounts can keep it on its own server instead, so it
 * follows the person between devices. The editors make no network request for it themselves.
 *
 * A comment is known by a key: a short hash of its author's name and of when it was written. The
 * same comment has the same key in every copy of a file, under any file name and for every person.
 * A key holds no text, but it is not a secret: whoever knows the author and the time can work it out.
 */
export interface CommentReadStateProvider {
	/** The ones of `keys` this person has read. Called when a document opens and as comments arrive. */
	read(keys: readonly string[], options?: { signal?: AbortSignal }): Promise<readonly string[]>;
	/** This person has now read the comments of `keys`. */
	markRead(keys: readonly string[]): Promise<void>;
	/** Reports comments read elsewhere, such as in another window. Returns a function that stops it. */
	subscribe?(onRead: (keys: readonly string[]) => void): () => void;
	/** Forgets what this person has read. Without it, the editor offers no way to clear it. */
	clear?(): Promise<void>;
}

/** How an editor tracks which comments were read. */
export interface CommentReadStateOptions {
	/** `false` turns it off: no unread cues, no Mark All as Read, nothing stored. Default `true`. */
	enabled?: boolean;
	/** Where it is kept; omitted, on this device. */
	provider?: CommentReadStateProvider;
}

/** The settings with the default filled in. */
export interface ResolvedCommentReadState {
	readonly enabled: boolean;
	readonly provider?: CommentReadStateProvider;
}

/** Anything but an explicit `false` leaves it on. */
export function resolveCommentReadState(
	options: CommentReadStateOptions | undefined,
	commentsEnabled = true,
): ResolvedCommentReadState {
	return {
		enabled: commentsEnabled && options?.enabled !== false,
		...(options?.provider ? { provider: options.provider } : {}),
	};
}
