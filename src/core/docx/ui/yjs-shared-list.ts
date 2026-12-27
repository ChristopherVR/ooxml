// The lists of a shared document (`list-step.ts`), one record for each entry (`name:id`), so that
// what two editors add or change at once is all kept: notes, headers, footers and page setup. The
// whole list is written to its attribute beside them for editors that know only that, with a check
// of its text in `<attribute>#`: when the check does not match, such an editor wrote the attribute
// last and its entries are the newer ones.
// Only an entry that was edited, added or removed has a record: giving one to the others too would
// let the copy made by one person's first edit win over the other person's edit of that entry.
import * as Y from 'yjs';
import { codecOf, entryKeys, isEntry, listNameOf, type Lists } from './list-step';
import { isNote, parseJsonList as parse } from './note-data';

/** Those whose entries are shared one by one; comment threads have maps of their own. */
export const ROOM_LISTS = ['noteParts', 'sectionParts', 'sections'] as const;
type RoomList = (typeof ROOM_LISTS)[number];

/** Where the text of notes, headers and footers is shared letter by letter (`docx/shared-content`). */
export interface StoryStore {
	/** The record `entry` of `key` with the text that everybody wrote in it. */
	entry(key: string, entry: string, records: Y.Map<string>): string;
	/** Gives `key`, which says `entry` before this person's first edit of it, a text to share. */
	begin(key: string, entry: string, records: Y.Map<string>): void;
	/** Writes what an edit made of the text of `key`. */
	write(key: string, entry: string): void;
	/** Says that the records this editor writes agree with the texts. */
	announce(): void;
	observe(listener: () => void): () => void;
	/** Told of each text this person writes in. */
	onWrite?: ((text: Y.XmlFragment) => void) | undefined;
	destroy(): void;
}

/** The text of an attribute taken apart, with whatever is no entry left out. */
interface EntryTexts {
	/** The JSON of each entry by its record's key, `name:id`. */
	entries: ReadonlyMap<string, string>;
	/** The names it has a list for. */
	names: readonly string[];
	check: string;
}

function checkOf(text: string): string {
	let hash = text.length;
	for (let index = 0; index < text.length; index++)
		hash = (Math.imul(hash, 31) + text.charCodeAt(index)) | 0;
	return String(hash);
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

export class SharedList {
	readonly records: Y.Map<string>;
	/** Both stores are being written: neither says yet what the list is. */
	writing = false;
	/** The entries that records decide about: one of these without a record is not in the document. */
	private readonly recorded: Y.Map<true>;
	private cached: { raw: unknown; value: unknown } | undefined;
	/** The last few texts taken apart: an edit asks for the same two again and again. */
	private readonly known = new Map<unknown, EntryTexts>();
	private readonly notes: boolean;
	private readonly unwatch: (() => void) | undefined;

	constructor(
		private readonly attributes: Y.Map<unknown>,
		readonly attribute: RoomList,
		private readonly body: Y.XmlFragment,
		private readonly stories?: StoryStore,
	) {
		this.notes = attribute === 'noteParts';
		const name = `docx:${this.notes ? 'notes' : attribute}`;
		this.records = attributes.doc!.getMap(name);
		this.recorded = attributes.doc!.getMap(`${name}:recorded`);
		for (const map of this.maps()) map.observe(this.changed);
		this.unwatch = stories?.observe(this.changed);
	}

	destroy(): void {
		for (const map of this.maps()) map.unobserve(this.changed);
		this.unwatch?.();
	}

	private maps(): Y.Map<unknown>[] {
		return [this.attributes, this.records, this.recorded] as Y.Map<unknown>[];
	}

	private readonly changed = (): void => {
		this.cached = undefined;
	};

	/** Whether `entry` is one that `key` may name. */
	private holds(key: string, entry: unknown): boolean {
		return (
			isEntry(entry) &&
			entryKeys(this.attribute, [key]).length > 0 &&
			key === `${listNameOf(key)}:${entry.id}` &&
			(!this.notes || isNote(entry))
		);
	}

	private takeApart(text: unknown): EntryTexts {
		const lists = codecOf(this.attribute).read(text) ?? {};
		const names = Object.keys(lists).filter(
			(name) => entryKeys(this.attribute, [`${name}:`]).length,
		);
		const entries = new Map<string, string>();
		for (const name of names)
			for (const entry of lists[name]!) {
				const key = `${name}:${entry.id}`;
				if (!entries.has(key) && this.holds(key, entry)) entries.set(key, JSON.stringify(entry));
			}
		return { entries, names, check: typeof text === 'string' ? checkOf(text) : '' };
	}

	/** The entry a record holds, when it is the one its key names. */
	private recordOf(key: string): string | undefined {
		const entry = parse(this.records.get(key));
		return this.holds(key, entry) ? this.withText(key, JSON.stringify(entry)) : undefined;
	}

	/** `entry` with what everybody wrote in it, where that can be read. */
	private withText(key: string, entry: string): string {
		const text = this.stories?.entry(key, entry, this.records) ?? entry;
		return text === entry || this.holds(key, parse(text)) ? text : entry;
	}

	/** The document's list with every editor's entries in it. */
	value(): unknown {
		const raw = this.attributes.get(this.attribute);
		if (!this.records.size && !this.recorded.size) return raw;
		const { cached } = this;
		if (cached && cached.raw === raw) return cached.value;
		const { entries, names, check } = this.textsOf(raw);
		const older = typeof raw !== 'string' || this.attributes.get(`${this.attribute}#`) !== check;
		const found = new Map<string, string[]>(names.map((name) => [name, []]));
		const add = (key: string, entry: string) => {
			const name = listNameOf(key);
			const list = found.get(name) ?? [];
			list.push(entry);
			found.set(name, list);
		};
		let body: Set<string> | undefined;
		const referenced = (key: string) => (body ??= referencedIn(this.body)).has(key);
		for (const [key, entry] of entries) {
			const record = this.records.get(key);
			// One without its record was taken out, or an older editor gave its id to a note of its own.
			if (record === undefined) {
				if (!this.recorded.has(key) || (this.notes && referenced(key))) add(key, entry);
			} else if (record === entry) add(key, this.withText(key, entry));
			else add(key, older ? entry : (this.recordOf(key) ?? entry));
		}
		// One the attribute lacks was added by someone else at the same time. A note may instead have
		// been deleted by an older editor, which leaves its record: it counts while it is referred to.
		for (const key of [...this.records.keys()].sort()) {
			if (entries.has(key)) continue;
			const entry = !this.notes || referenced(key) ? this.recordOf(key) : undefined;
			if (entry) add(key, entry);
		}
		const lists = [...found].map(([name, list]) => `"${name}":[${list.join()}]`);
		let value: string | null = null;
		if (lists.length || typeof raw === 'string') {
			value = `{${lists.join()}}`;
			if (!this.notes) {
				const { read, write } = codecOf(this.attribute);
				// Once more, as reading it leaves out what a record holds that is nothing.
				value = write(read(write(JSON.parse(value) as Lists))!);
			}
		}
		// Where the body was asked, the answer changes with it.
		this.cached = body ? undefined : { raw, value };
		return value;
	}

	/** The entries that differ between two texts of the attribute, as they were and as they are. */
	private changedBetween(previous: unknown, next: unknown) {
		const before = this.textsOf(previous).entries;
		const after = this.textsOf(next).entries;
		return [...new Set([...before.keys(), ...after.keys()])]
			.map((key) => ({ key, was: before.get(key), is: after.get(key) }))
			.filter(({ was, is }) => was !== is);
	}

	/** The entries of `previous`, by key, that `next` lacks. */
	missingIn(next: unknown, previous: unknown): Map<string, string> {
		return new Map(
			this.changedBetween(previous, next).flatMap(({ key, was, is }) =>
				was !== undefined && is === undefined ? [[key, was] as const] : [],
			),
		);
	}

	/** Stores an edit: the entries that differ between `previous` and `next`. */
	store(previous: unknown, next: unknown): void {
		this.write(() => {
			for (const { key, is } of this.changedBetween(previous, next))
				if (is !== undefined) {
					this.records.set(key, is);
					this.stories?.write(key, is);
					// The text of a header stays on record: someone else may give it to a section meanwhile.
				} else if (listNameOf(key) !== 'content') this.records.delete(key);
			// Without whatever is no entry: a room where nobody edited one shows the attribute as it is.
			const { read, write } = codecOf(this.attribute);
			const lists = this.notes ? undefined : read(next);
			this.writeAttribute(lists ? write(lists) : next);
		});
	}

	/**
	 * Puts the entries an edit is about to change on record as they were. Not part of the edit's undo
	 * step, which so has a state to go back to whatever others write to the attribute meanwhile.
	 */
	prepare(previous: unknown, next: unknown): void {
		const raw = this.attributes.get(this.attribute);
		const changed = this.changedBetween(previous, next);
		// Before the records are written: who wrote them last says whether their text counts.
		this.begin(changed.map(({ key, was, is }) => [key, (was ?? is)!]));
		this.write(() => {
			this.stories?.announce();
			for (const { key, was } of changed) {
				if (this.recorded.has(key)) continue;
				this.recorded.set(key, true);
				if (was !== undefined) this.records.set(key, was);
			}
			if (this.attributes.get(`${this.attribute}#`) === undefined) this.writeAttribute(raw);
		});
	}

	/** Writes what `value()` makes of the room where the attribute does not say it. */
	settle(): void {
		const value = this.value();
		if (!this.behind || typeof value !== 'string') return;
		const late = [...this.textsOf(value).entries].filter(([key, entry]) => {
			const record = this.records.get(key);
			return record !== entry && (record !== undefined || this.recorded.has(key));
		});
		this.begin(late);
		this.write(() => {
			if (late.length) this.stories?.announce();
			for (const [key, entry] of late) this.records.set(key, entry);
			this.writeAttribute(value);
		});
	}

	/** Whether the attribute lacks what the records hold, or an older editor wrote it. */
	get behind(): boolean {
		if (!this.records.size && !this.recorded.size) return false;
		const raw = this.attributes.get(this.attribute);
		const value = this.value();
		return (
			typeof value === 'string' &&
			(value !== raw || this.attributes.get(`${this.attribute}#`) !== this.textsOf(raw).check)
		);
	}

	private textsOf(text: unknown): EntryTexts {
		let texts = this.known.get(text);
		if (!texts) {
			if (this.known.size > 3) this.known.delete(this.known.keys().next().value);
			this.known.set(text, (texts = this.takeApart(text)));
		}
		return texts;
	}

	private write(action: () => void): void {
		this.alone(() =>
			this.attributes.doc!.transact(() => {
				action();
				this.cached = undefined;
			}),
		);
	}

	/** Gives the entries a text to share, in updates of their own that are nobody's edit. */
	private begin(entries: readonly (readonly [string, string])[]): void {
		const { stories } = this;
		if (stories)
			this.alone(() => {
				for (const [key, entry] of entries) stories.begin(key, entry, this.records);
			});
	}

	/** Runs what must not be shown before all of it is written. */
	private alone(action: () => void): void {
		this.writing = true;
		try {
			action();
		} finally {
			this.writing = false;
		}
	}

	private writeAttribute(value: unknown): void {
		if (this.attributes.get(this.attribute) !== value) this.attributes.set(this.attribute, value);
		if (typeof value !== 'string') return;
		const { check } = this.textsOf(value);
		if (this.attributes.get(`${this.attribute}#`) !== check)
			this.attributes.set(`${this.attribute}#`, check);
	}
}
