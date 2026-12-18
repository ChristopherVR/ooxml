// The footnotes and endnotes of a shared document, one record each (`kind:id`), so that notes which
// two editors add or change at once are all kept. The whole `noteParts` attribute is written beside
// them for editors that know only that, with a check of its text in `noteParts#`: when the check
// does not match, such an editor wrote the attribute last and its notes are the newer ones.
import type * as Y from 'yjs';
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

export class SharedNoteParts {
	/** Both stores are being written: neither says yet what the notes are. */
	writing = false;
	private cached: { raw: unknown; value: unknown } | undefined;

	constructor(
		private readonly attributes: Y.Map<unknown>,
		readonly records: Y.Map<string>,
	) {
		const changed = () => (this.cached = undefined);
		attributes.observe(changed);
		records.observe(changed);
	}

	/** The document's `noteParts` with every editor's notes in it. */
	value(): unknown {
		const raw = this.attributes.get(ATTRIBUTE);
		if (!this.records.size) return raw;
		const { cached } = this;
		if (cached && cached.raw === raw) return cached.value;
		const current =
			typeof raw === 'string' && this.attributes.get(CHECK) === checkOf(raw) ? 'records' : 'raw';
		const lists = parse(raw);
		const found = new Map<string, Note[]>(KINDS.map((kind) => [kind, []]));
		const seen = new Set<string>();
		for (const kind of KINDS)
			for (const note of lists[kind] ?? []) {
				const key = `${kind}:${note.id}`;
				seen.add(key);
				const record = this.records.get(key);
				if (current === 'raw') found.get(kind)!.push(note);
				else if (record !== undefined) found.get(kind)!.push(parseNote(record) ?? note);
			}
		for (const key of [...this.records.keys()].sort()) {
			const note = seen.has(key) ? undefined : parseNote(this.records.get(key)!);
			if (note) found.get(key.slice(0, key.indexOf(':')))?.push(note);
		}
		const next: NoteLists = {};
		for (const kind of KINDS) {
			const notes = found.get(kind)!;
			if (notes.length || lists[kind]) next[kind] = notes;
		}
		const value = JSON.stringify(next);
		this.cached = { raw, value };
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

	/** The first edit of a room gives each of its notes a record. Not part of the edit's undo step. */
	prepare(): void {
		const raw = this.attributes.get(ATTRIBUTE);
		if (typeof raw !== 'string' || this.attributes.get(CHECK) === checkOf(raw)) return;
		this.settle();
	}

	/** Writes what `value()` makes of the room where the attribute does not say it. */
	settle(): void {
		const value = this.value();
		const raw = this.attributes.get(ATTRIBUTE);
		if (typeof value !== 'string') return;
		if (value === raw && this.attributes.get(CHECK) === checkOf(value)) return;
		this.write(() => {
			for (const [key, note] of recordsOf(value))
				if (this.records.get(key) !== note) this.records.set(key, note);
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
