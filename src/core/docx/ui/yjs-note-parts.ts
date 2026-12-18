// The footnotes and endnotes of a shared document, one record each (`kind:id`), so that notes which
// two editors add or change at once are all kept. The whole `noteParts` attribute is written beside
// them for editors that know only that, with a check of its text in `noteParts#`: when the check
// does not match, such an editor wrote the attribute last and its notes are the newer ones.
// Only a note that was edited, added or removed has a record: giving one to the others too would let
// the copy made by one person's first edit win over the other person's edit of that note.
import * as Y from 'yjs';
import type { Note } from '../model';

const KINDS = ['footnotes', 'endnotes'] as const;
type Kind = (typeof KINDS)[number];

const ATTRIBUTE = 'noteParts';
const CHECK = 'noteParts#';

const isNote = (value: unknown): value is Note =>
	typeof (value as Note | null)?.id === 'string' && Array.isArray((value as Note).blocks);

function parse(text: unknown): unknown {
	if (typeof text !== 'string') return undefined;
	try {
		return JSON.parse(text);
	} catch {
		return undefined;
	}
}

/** The text of `noteParts` taken apart, with whatever is no note left out. */
interface NoteTexts {
	/** The JSON of each note by its record's key, `kind:id`. */
	notes: ReadonlyMap<string, string>;
	/** The kinds it has a list of. */
	kinds: readonly Kind[];
	check: string;
}

function checkOf(text: string): string {
	let hash = text.length;
	for (let index = 0; index < text.length; index++)
		hash = (Math.imul(hash, 31) + text.charCodeAt(index)) | 0;
	return String(hash);
}

function takeApart(text: unknown): NoteTexts {
	const lists = parse(text) as Partial<Record<Kind, unknown>> | null | undefined;
	const kinds = KINDS.filter((kind) => Array.isArray(lists?.[kind]));
	const notes = new Map<string, string>();
	for (const kind of kinds)
		for (const note of lists![kind] as unknown[]) {
			const key = isNote(note) ? `${kind}:${note.id}` : undefined;
			if (key && !notes.has(key)) notes.set(key, JSON.stringify(note));
		}
	return { notes, kinds, check: typeof text === 'string' ? checkOf(text) : '' };
}

const kindOf = (key: string) => KINDS.find((kind) => key.startsWith(`${kind}:`));

/** The note a record holds, when it is the note its key names. */
function recordedNote(key: string, text: unknown): string | undefined {
	const note = parse(text);
	return isNote(note) && key === `${kindOf(key)}:${note.id}` ? JSON.stringify(note) : undefined;
}

/** The `kind:id` of each note the shared body refers to. */
function referencedIn(body: Y.XmlFragment): Set<string> {
	const found = new Set<string>();
	const left: Y.XmlFragment[] = [body];
	for (let parent = left.pop(); parent; parent = left.pop())
		for (const child of parent.toArray()) {
			if (!(child instanceof Y.XmlElement)) continue;
			if (child.nodeName === 'noteReference')
				found.add(`${child.getAttribute('kind')}s:${child.getAttribute('id')}`);
			else left.push(child);
		}
	return found;
}

/**
 * Whether a transaction only numbers note references. The numbers that follow a co-author's note are
 * written with the next thing this person does, and are no step of their undo history.
 */
export const onlyNumbersNotes = ({ changed }: Y.Transaction): boolean =>
	changed.size > 0 &&
	[...changed].every(
		([type, keys]) =>
			(type as unknown) instanceof Y.XmlElement &&
			(type as unknown as Y.XmlElement).nodeName === 'noteReference' &&
			[...keys].every((key) => key === 'number' || key === 'label'),
	);

export class SharedNoteParts {
	/** Both stores are being written: neither says yet what the notes are. */
	writing = false;
	private cached: { raw: unknown; value: unknown } | undefined;
	/** The last few texts taken apart: an edit asks for the same two again and again. */
	private readonly known = new Map<unknown, NoteTexts>();

	constructor(
		private readonly attributes: Y.Map<unknown>,
		readonly records: Y.Map<string>,
		/** The notes that records decide about: one of these without a record is not in the document. */
		private readonly recorded: Y.Map<true>,
		private readonly body: Y.XmlFragment,
	) {
		const changed = () => (this.cached = undefined);
		attributes.observe(changed);
		records.observe(changed);
		recorded.observe(changed);
	}

	/** The document's `noteParts` with every editor's notes in it. */
	value(): unknown {
		const raw = this.attributes.get(ATTRIBUTE);
		if (!this.records.size && !this.recorded.size) return raw;
		const { cached } = this;
		if (cached && cached.raw === raw) return cached.value;
		const { notes, kinds, check } = this.textsOf(raw);
		const older = typeof raw !== 'string' || this.attributes.get(CHECK) !== check;
		const found = new Map<Kind, string[]>(kinds.map((kind) => [kind, []]));
		const add = (key: string, note: string) => {
			const kind = kindOf(key)!;
			const list = found.get(kind);
			if (list) list.push(note);
			else found.set(kind, [note]);
		};
		let body: Set<string> | undefined;
		const referenced = (key: string) => (body ??= referencedIn(this.body)).has(key);
		for (const [key, note] of notes) {
			const record = this.records.get(key);
			// One without its record was taken out, or an older editor gave its id to a note of its own.
			if (record === undefined) {
				if (!this.recorded.has(key) || referenced(key)) add(key, note);
			} else add(key, older || record === note ? note : (recordedNote(key, record) ?? note));
		}
		// A note the attribute lacks was added by someone else at the same time, or deleted by an
		// older editor, which leaves its record: it belongs to the document while it is referred to.
		for (const key of [...this.records.keys()].sort()) {
			if (notes.has(key)) continue;
			const note = referenced(key) ? recordedNote(key, this.records.get(key)) : undefined;
			if (note) add(key, note);
		}
		const lists = KINDS.flatMap((kind) => {
			const list = found.get(kind);
			return list ? [`"${kind}":[${list.join()}]`] : [];
		});
		const value = lists.length || typeof raw === 'string' ? `{${lists.join()}}` : null;
		// Where the body was asked, the answer changes with it.
		this.cached = body ? undefined : { raw, value };
		return value;
	}

	/** Calls `listener` when another editor changed the notes; returns how to stop. */
	observe(listener: () => void): () => void {
		this.records.observe(listener);
		return () => this.records.unobserve(listener);
	}

	/** Stores an edit: the notes that differ between `previous` and `next`. */
	store(previous: unknown, next: unknown): void {
		const before = this.textsOf(previous).notes;
		const after = this.textsOf(next).notes;
		this.write(() => {
			for (const [key, note] of after) if (before.get(key) !== note) this.records.set(key, note);
			for (const key of before.keys()) if (!after.has(key)) this.records.delete(key);
			this.writeAttribute(next);
		});
	}

	/**
	 * Puts the notes an edit is about to change on record as they were. Not part of the edit's undo
	 * step, which so has a state to go back to whatever others write to the attribute meanwhile.
	 */
	prepare(previous: unknown, next: unknown): void {
		const before = this.textsOf(previous).notes;
		const after = this.textsOf(next).notes;
		const raw = this.attributes.get(ATTRIBUTE);
		this.write(() => {
			for (const key of new Set([...before.keys(), ...after.keys()])) {
				const note = before.get(key);
				if (note === after.get(key) || this.recorded.has(key)) continue;
				this.recorded.set(key, true);
				if (note !== undefined) this.records.set(key, note);
			}
			if (this.attributes.get(CHECK) === undefined) this.writeAttribute(raw);
		});
	}

	/** Writes what `value()` makes of the room where the attribute does not say it. */
	settle(): void {
		const value = this.value();
		if (!this.behind || typeof value !== 'string') return;
		this.write(() => {
			for (const [key, note] of this.textsOf(value).notes) {
				const record = this.records.get(key);
				if (record !== note && (record !== undefined || this.recorded.has(key)))
					this.records.set(key, note);
			}
			this.writeAttribute(value);
		});
	}

	/** Whether the attribute lacks what the records hold, or an older editor wrote it. */
	get behind(): boolean {
		if (!this.records.size && !this.recorded.size) return false;
		const raw = this.attributes.get(ATTRIBUTE);
		const value = this.value();
		return (
			typeof value === 'string' &&
			(value !== raw || this.attributes.get(CHECK) !== this.textsOf(raw).check)
		);
	}

	private textsOf(text: unknown): NoteTexts {
		let texts = this.known.get(text);
		if (!texts) {
			if (this.known.size > 3) this.known.delete(this.known.keys().next().value);
			this.known.set(text, (texts = takeApart(text)));
		}
		return texts;
	}

	private write(action: () => void): void {
		this.writing = true;
		try {
			this.attributes.doc!.transact(() => {
				action();
				this.cached = undefined;
			});
		} finally {
			this.writing = false;
		}
	}

	private writeAttribute(value: unknown): void {
		if (this.attributes.get(ATTRIBUTE) !== value) this.attributes.set(ATTRIBUTE, value);
		if (typeof value !== 'string') return;
		const { check } = this.textsOf(value);
		if (this.attributes.get(CHECK) !== check) this.attributes.set(CHECK, check);
	}
}
