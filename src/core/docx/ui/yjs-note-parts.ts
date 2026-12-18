// The footnotes and endnotes of a shared document, one record each (`kind:id`), so that notes which
// two editors add or change at once are all kept. The whole `noteParts` attribute is written beside
// them for editors that know only that, with a check of its text in `noteParts#`: when the check
// does not match, such an editor wrote the attribute last and its notes are the newer ones.
// Only a note that was edited, added or removed has a record: giving one to the others too would let
// the copy made by one person's first edit win over the other person's edit of that note.
import * as Y from 'yjs';
import type { Note } from '../model';

const KINDS = ['footnotes', 'endnotes'] as const;
type NoteLists = Partial<Record<(typeof KINDS)[number], Note[]>>;

const ATTRIBUTE = 'noteParts';
const CHECK = 'noteParts#';

const isNote = (value: unknown): value is Note =>
	typeof (value as Note | null)?.id === 'string' && Array.isArray((value as Note).blocks);

function parse(value: unknown): NoteLists {
	if (typeof value !== 'string') return {};
	try {
		return (JSON.parse(value) as NoteLists | null) ?? {};
	} catch {
		return {};
	}
}

function parseNote(value: string): Note | undefined {
	try {
		const note: unknown = JSON.parse(value);
		return isNote(note) ? note : undefined;
	} catch {
		return undefined;
	}
}

function checkOf(text: string): string {
	let hash = text.length;
	for (let index = 0; index < text.length; index++)
		hash = (Math.imul(hash, 31) + text.charCodeAt(index)) | 0;
	return String(hash);
}

/** Every note as its record: `kind:id` and its JSON. */
function recordsOf(value: unknown): Map<string, string> {
	const lists = parse(value);
	return new Map(
		KINDS.flatMap((kind) =>
			(lists[kind] ?? []).map((note) => [`${kind}:${note.id}`, JSON.stringify(note)] as const),
		),
	);
}

/** The `kind:id` of each note the shared body refers to. */
function referencedIn(body: Y.XmlFragment, found = new Set<string>()): Set<string> {
	for (const child of body.toArray()) {
		if (!(child instanceof Y.XmlElement)) continue;
		if (child.nodeName === 'noteReference')
			found.add(`${child.getAttribute('kind')}s:${child.getAttribute('id')}`);
		else referencedIn(child, found);
	}
	return found;
}

export class SharedNoteParts {
	/** Both stores are being written: neither says yet what the notes are. */
	writing = false;
	private cached: { raw: unknown; value: unknown } | undefined;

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
		if (!this.records.size) return raw;
		const { cached } = this;
		if (cached && cached.raw === raw) return cached.value;
		const older = typeof raw !== 'string' || this.attributes.get(CHECK) !== checkOf(raw);
		const lists = parse(raw);
		const found = new Map<string, Note[]>(KINDS.map((kind) => [kind, []]));
		const seen = new Set<string>();
		for (const kind of KINDS)
			for (const note of lists[kind] ?? []) {
				const key = `${kind}:${note.id}`;
				seen.add(key);
				const record = this.records.get(key);
				if (record === undefined ? !this.recorded.has(key) : older) found.get(kind)!.push(note);
				else if (record !== undefined) found.get(kind)!.push(parseNote(record) ?? note);
			}
		// A note the attribute lacks was added by someone else at the same time, or deleted by an
		// older editor, which leaves its record: it belongs to the document while it is referred to.
		const others = [...this.records.keys()].filter((key) => !seen.has(key)).sort();
		const referenced = others.length ? referencedIn(this.body) : seen;
		for (const key of others) {
			const note = referenced.has(key) ? parseNote(this.records.get(key)!) : undefined;
			if (note) found.get(key.slice(0, key.indexOf(':')))?.push(note);
		}
		const next: NoteLists = {};
		for (const kind of KINDS) {
			const notes = found.get(kind)!;
			if (notes.length || lists[kind]) next[kind] = notes;
		}
		const value = JSON.stringify(next);
		// With a note left out the answer changes with the body.
		this.cached = others.every((key) => referenced.has(key)) ? { raw, value } : undefined;
		return value;
	}

	/** Calls `listener` when another editor changed the notes; returns how to stop. */
	observe(listener: () => void): () => void {
		this.records.observe(listener);
		return () => this.records.unobserve(listener);
	}

	/** Stores an edit: the notes that differ between `previous` and `next`. */
	store(previous: unknown, next: unknown): void {
		const before = recordsOf(previous);
		const after = recordsOf(next);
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
		const before = recordsOf(previous);
		const after = recordsOf(next);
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
			for (const [key, note] of recordsOf(value))
				if (this.recorded.has(key) && this.records.get(key) !== note) this.records.set(key, note);
			this.writeAttribute(value);
		});
	}

	/** Whether the attribute lacks what the records hold, or an older editor wrote it. */
	get behind(): boolean {
		const raw = this.attributes.get(ATTRIBUTE);
		return (
			this.records.size > 0 &&
			typeof raw === 'string' &&
			(this.value() !== raw || this.attributes.get(CHECK) !== checkOf(raw))
		);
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
		if (typeof value === 'string') this.attributes.set(CHECK, checkOf(value));
	}
}
