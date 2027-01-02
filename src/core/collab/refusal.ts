// What a collaboration session refuses, in one vocabulary every product shares, so each can tell its
// user why in their own language (the messages are keys of `collabStrings` in `ooxml-core/i18n`).
// New code.

/**
 * Why an update was refused.
 * - `too-large`: an update from the room is over the byte or allocation budget of one update.
 * - `malformed`: an update from the room is not a well-formed Yjs update.
 * - `server-rejected`: the server refused a change this client sent.
 * - `server-full`: the shared document is at the server's size limit.
 */
export type UpdateRefusalCode = 'too-large' | 'malformed' | 'server-rejected' | 'server-full';

/** The English message of each refusal, also its translation key. */
export const UPDATE_REFUSAL_MESSAGES: Readonly<Record<UpdateRefusalCode, string>> = {
	'too-large':
		'A change from the shared session is too large to apply here, so sharing stopped. Your copy is unchanged.',
	malformed:
		'A change from the shared session could not be read, so sharing stopped. Your copy is unchanged.',
	'server-rejected':
		'The server refused your latest change, so sharing stopped. Your copy keeps the change.',
	'server-full':
		'The shared document has reached the size limit of the server, so sharing stopped. Your copy keeps your latest change.',
};

/**
 * A refused update. `message` is the sentence to show, English unless a product passes its
 * translation (see {@link UPDATE_REFUSAL_MESSAGES}); `detail` says what was refused, for logs.
 */
export class UpdateRefusedError extends Error {
	override readonly name = 'UpdateRefusedError';
	constructor(
		readonly code: UpdateRefusalCode,
		readonly detail: string,
		message: string = UPDATE_REFUSAL_MESSAGES[code],
	) {
		super(message);
	}
}

/** A value a collaborator wrote that this client left out, because its field does not allow it. */
export interface LeftOutValue {
	/** The part of the shared document it was written to, such as `links`. */
	readonly part: string;
	/** The field, or `entry` when the whole item was left out. */
	readonly field: string;
}

/** The English message shown when values a collaborator sent were left out; its translation key. */
export const LEFT_OUT_MESSAGE =
	'Content a collaborator sent was left out because it is not allowed here, such as an unsafe link or file type.';

/**
 * The English message shown when a save wrote drawings of collaborators as their text, because the
 * file cannot hold them; its translation key.
 */
export const DRAWINGS_AS_TEXT_MESSAGE =
	'Some drawings added by others could not be saved. The saved file has their text instead.';

/**
 * The English message shown when a file was saved without drawings whose parts only the editor of the
 * person who pasted them has; its translation key. `{names}` stands for them.
 */
export const DRAWINGS_NOT_HERE_MESSAGE =
	'The saved file does not have these drawings: {names}. They were pasted before the document was shared, so the person who pasted them has to save it.';

/** The English message shown when a list someone made cannot be shared; its translation key. */
export const LIST_NOT_SHARED_MESSAGE =
	'A list you made cannot be shared, because this document has too many lists or the list is too large. Others see its items without bullets or numbers.';

/**
 * The English message shown when text is in a list of someone else that did not come with it; its
 * translation key.
 */
export const LIST_NOT_RECEIVED_MESSAGE =
	'Some paragraphs are in a list that could not be shared. They have no bullets or numbers here, or in a file you save.';

/**
 * The English message shown when the document of a room took the place of one with changes that are
 * not in it; its translation key.
 */
export const CHANGES_REPLACED_MESSAGE =
	'The shared document has replaced the one you had open. Changes you made before joining are not in it.';

/**
 * Whether `error` is an {@link UpdateRefusedError}, also one made by another copy of this package
 * (a host's own session), which `instanceof` would miss.
 */
export function isUpdateRefusal(error: unknown): error is UpdateRefusedError {
	return (
		error instanceof UpdateRefusedError ||
		(error instanceof Error &&
			error.name === 'UpdateRefusedError' &&
			Object.hasOwn(UPDATE_REFUSAL_MESSAGES, (error as { code?: unknown }).code as string))
	);
}
