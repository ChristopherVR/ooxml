/**
 * Replacing the content of the open document, as an approved assistant edit does: one contract on
 * every editor element, and the one reading of when it must be refused.
 */
export interface ReplaceableContent {
	/**
	 * Shows `bytes`, an edited copy of the open document, as a change of that document, where
	 * `load()` opens another file: its name, storage, read-only flag and recovery data stay, the
	 * document is left with unsaved changes, and no load event is fired. Rejects, with the document
	 * as it was, when it is read-only, shared in a room that owns its content, still loading, or
	 * was edited, replaced or unmounted while the bytes were read.
	 */
	replaceContent(bytes: Uint8Array | ArrayBuffer): Promise<void>;
}

/** A refusal is not a failure of the file: editors do not report an `AbortError` as one. */
const refusal = (message: string): Error =>
	Object.assign(new Error(message), { name: 'AbortError' });

export const isReplacementRefusal = (cause: unknown): boolean =>
	cause instanceof Error && cause.name === 'AbortError';

/** Throws the reason the content cannot be replaced now. */
export function assertReplaceable(state: {
	/** The document the bytes were made from is still the mounted one. */
	open: boolean;
	/** An edit came after the bytes were handed over. */
	changed?: boolean;
	readOnly?: boolean;
	/** A room owns the content and would replace it. */
	shared?: boolean;
}): void {
	if (!state.open)
		throw refusal('The document is no longer open, so its content was not replaced.');
	if (state.readOnly)
		throw refusal('The document is read-only, so its content cannot be replaced.');
	if (state.shared)
		throw refusal(
			'The document is shared in a room, which owns its content. Leave the room first.',
		);
	if (state.changed)
		throw refusal('The document changed while its new content was read, so it was not replaced.');
}
