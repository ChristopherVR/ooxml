/**
 * collaboration-shared-texts.ts: where the merge of texts that several people type in at the same
 * moment (`shared-text/`) plugs into the readers and writers of a room.
 *
 * That code is only needed in a session, so it is loaded when one opens and put here for its
 * document. Without it a text is what Yjs makes of everybody's letters.
 */
import type { DeltaOp } from './collaboration-text-codec';

export interface SharedTexts {
	/** What everybody sees of `text`: whole words, also before the room was set right. */
	read(text: unknown): readonly DeltaOp[] | undefined;
	/** Set `text` right, which this page is about to write into. Outside a transaction. */
	settle(text: unknown): void;
	/**
	 * Note in the open transaction what this page did to the words of the texts it changed.
	 * `isTyping`: letter by letter in an open editor.
	 */
	note(isTyping?: boolean): void;
	/** Nothing more is typed. */
	finish(): void;
	/** Whether a word of this page's lost against another's in `text`, and which time. */
	lost(text: unknown): string | undefined;
}

const KEY = Symbol.for('ooxml-core.shared-texts');

/** One for the page: a CommonJS build has a copy of this module in each of its entries. */
const all = (): WeakMap<object, SharedTexts> =>
	((globalThis as { [KEY]?: WeakMap<object, SharedTexts> })[KEY] ??= new WeakMap());

export const sharedTextsOf = (doc: object): SharedTexts | undefined => all().get(doc);

export function setSharedTexts(doc: object, value: SharedTexts | undefined): void {
	if (value) {
		all().set(doc, value);
	} else {
		all().delete(doc);
	}
}
