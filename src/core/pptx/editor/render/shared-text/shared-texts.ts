/**
 * shared-texts.ts: of a word that two people change at the same moment one whole version stays.
 *
 * Every page writes a word it changes again as a whole and notes which letters it stands for
 * (word-changes.ts, word-notes.ts). Pages that write in a text take the versions out that lost
 * (word-conflicts.ts); everybody else is shown the text without them.
 */
import type { DeltaOp } from '../collaboration-text-codec';
import { type SharedTexts, setSharedTexts, setTakeInText } from '../collaboration-shared-texts';
import type { PptxSmartArtData, TextSegment } from '../../../index';
import { withTypedText } from './converted-text';
import { Places } from './letter-places';
import { missingSpaces } from './missing-spaces';
import { TextBreaks } from './text-breaks';
import { forget, indexAt, insertParts, keyOf, sliceOf, type TextPage } from './text-page';
import {
	isLetter,
	isWithin,
	isYText,
	textIdOf,
	type Unit,
	unitsOf,
	wordsAt,
	type YId,
	type YText,
	type YTransaction,
} from './text-units';
import { TypedAhead } from './typed-ahead';
import { TypedVersion } from './typed-version';
import { TypedWords } from './typed-words';
import { UnfinishedWords } from './unfinished-words';
import { undoneSpaces, undoneWords } from './undone-words';
import { partedAgain, type WordChanges, wordChanges } from './word-changes';
import { wordConflicts } from './word-conflicts';
import { type NotesMap, type WordNote, WordNotes, YDOC_TEXTS_KEY } from './word-notes';

/** Letters of this page's that are remembered after they went. */
const MAX_LETTERS = 2000;

/** Whoever types on does not take the notice away before anybody could have read it. */
const NOTICE_TIME = 5000;

/** Origin of what sets a text right: nobody's own edit, so no undo history has it. */
export const TEXT_REPAIR_ORIGIN = 'pptx-viewer:text-repair';

/** The people whose word went, and what tells that time from another one. */
type Losers = ReadonlyMap<number, string>;

/** Whether all words are there that were before: both wrote the same, so nobody lost anything. */
function isStillThere(units: readonly Unit[], out: ReadonlySet<number>): boolean {
	const left = new Map<string, number>();
	const count = (isIn: (unit: Unit, place: number) => boolean, step: number): boolean => {
		const places = units.flatMap((unit, place) => (isIn(unit, place) ? [place] : []));
		return wordsAt(units, places).every(({ text }) => {
			left.set(text, (left.get(text) ?? 0) + step);
			return left.get(text)! >= 0;
		});
	};
	return (
		count((unit, place) => unit.alive && !out.has(place), 1) &&
		count((unit) => unit.isGone || (unit.alive && !unit.isNew), -1)
	);
}

export interface SharedTextDoc {
	readonly clientID: number;
	readonly _transaction: YTransaction | null;
	readonly store: {
		readonly clients: ReadonlyMap<number, readonly { readonly id: YId; readonly length: number }[]>;
		/** What came before something that it needs. */
		readonly pendingStructs?: unknown;
	};
	getMap(name: string): unknown;
	transact(run: (transaction: YTransaction) => void, origin?: unknown): void;
	on(event: string, listener: (transaction: YTransaction) => void): void;
	off(event: string, listener: (transaction: YTransaction) => void): void;
}

const isUndo = (origin: unknown): boolean => {
	const { undoing, redoing } = (origin ?? {}) as { undoing?: unknown; redoing?: unknown };
	return undoing === true || redoing === true;
};

class RoomTexts implements SharedTexts, TextPage {
	readonly ids = new Set<number>();
	readonly notes: WordNotes;
	readonly #doc: SharedTextDoc;
	readonly #map: NotesMap;
	readonly #breaks = new TextBreaks(this);
	readonly #typed = new TypedWords(this);
	readonly #ahead = new TypedAhead(this, () => this.finish());
	readonly #version = new TypedVersion(this, () => this.finish());
	readonly #unfinished = new UnfinishedWords((textId, text) => {
		this.#shown.delete(text);
		this.#settle(textId, text);
	});
	/** What others are shown of a text whose words are not settled, until it changes. */
	#shown = new WeakMap<YText, readonly DeltaOp[] | false>();
	/** The texts this page writes in. */
	readonly #own = new Map<string, YText>();
	/** Those of them that are to be looked at once nothing is missing any more. */
	readonly #waiting = new Set<string>();
	/** The word of this page's that lost last in a text. */
	readonly #lost = new Map<string, { readonly notice: string; readonly time: number }>();
	readonly #listen = (transaction: YTransaction): void => this.#changed(transaction);
	#noted: YTransaction | undefined;
	/** The notes that just came. */
	#fresh: WordNote[] = [];
	/** This page's letters that went without a note so far. Yjs does not keep them. */
	readonly #letters = new Map<string, string>();
	/** The last answer of `units`, until the document changes. */
	#units:
		| { text: YText; transaction?: YTransaction | undefined; units?: Unit[] | undefined }
		| undefined;

	constructor(doc: SharedTextDoc) {
		this.#doc = doc;
		this.#map = doc.getMap(YDOC_TEXTS_KEY) as NotesMap;
		this.notes = new WordNotes(this.#map);
		doc.on('beforeObserverCalls', this.#listen);
	}

	dispose(): void {
		this.#doc.off('beforeObserverCalls', this.#listen);
		this.#unfinished.dispose();
		this.finish();
	}

	get clientID(): number {
		return this.#doc.clientID;
	}

	clock(): number {
		const last = this.#doc.store.clients.get(this.clientID)?.at(-1);
		return last ? last.id.clock + last.length : 0;
	}

	repair(run: (transaction: YTransaction) => void): void {
		this.#doc.transact((transaction) => {
			const clock = this.clock();
			run(transaction);
			if (this.clock() > clock) {
				this.#version.skip(clock);
			}
		}, TEXT_REPAIR_ORIGIN);
		// While observers are called, this page only hears of its own change after them.
		this.#units = undefined;
	}

	units(text: YText, transaction?: YTransaction): readonly Unit[] | undefined {
		if (this.#units?.text !== text || this.#units.transaction !== transaction) {
			this.#units = { text, transaction, units: this.#withFresh(unitsOf(text, transaction)) };
		}
		return this.#units.units;
	}

	/** What is gone may be known before the note about it: then it counts as gone when that comes. */
	#withFresh(units: Unit[] | undefined): Unit[] | undefined {
		if (this.#fresh.length === 0 || !units) {
			return units;
		}
		return units.map((unit) => {
			if (unit.alive || unit.isGone) {
				return unit;
			}
			const key = keyOf(unit);
			// Not what this page took out itself, or is known to be gone for another reason.
			const char =
				this.#letters.get(key) ??
				(this.notes.gaps.has(unit) ? ' ' : this.ids.has(unit.client) ? '' : unit.char);
			const isGone =
				char !== '' &&
				this.#fresh.some(({ targets }) => targets.some((range) => isWithin(range, unit)));
			return isGone ? { ...unit, isGone, char } : unit;
		});
	}

	#changed(transaction: YTransaction): void {
		this.#units = undefined;
		const changed = new Set<string>();
		// The texts in which nothing was to go before this page itself wrote there.
		const clean = new Set<YText>();
		this.#fresh = [];
		for (const [type, keys] of transaction.changed) {
			if (type === this.#map) {
				this.#shown = new WeakMap();
				for (const key of keys) {
					const id = key === null ? undefined : this.notes.changed(key);
					if (id !== undefined) {
						changed.add(id);
						this.#fresh.push(...this.notes.at(key!));
					}
				}
			} else if (isYText(type)) {
				if (transaction.local && this.#shown.get(type) === false) {
					clean.add(type);
				}
				this.#shown.delete(type);
				// Yjs forgets them itself, but only when it calls the observers, and this comes before that.
				if (!transaction.local && type._searchMarker) {
					type._searchMarker.length = 0;
				}
				const id = textIdOf(type);
				if (id !== undefined) {
					changed.add(id);
				}
			}
		}
		if (transaction.origin === TEXT_REPAIR_ORIGIN) {
			this.#fresh = [];
			return;
		}
		if (transaction.local && isUndo(transaction.origin)) {
			this.#noteUndone(transaction);
		}
		if (!this.#doc.store.pendingStructs) {
			this.#waiting.forEach((id) => changed.add(id));
			this.#waiting.clear();
		}
		for (const id of changed) {
			const text = this.#own.get(id);
			if (text?._item?.deleted) {
				this.#own.delete(id);
			} else if (text) {
				this.#noteGaps(id, text, transaction);
				let losers: Losers = new Map();
				if (!transaction.local) {
					losers = this.#losersOf(id, text, transaction);
					this.#typed.restore(id, text, transaction);
					this.#typed.rejoin(id, text, transaction);
					this.#breaks.keep(text);
				}
				if (this.#fresh.length === 0 && clean.has(text)) {
					// Without a note nothing it wrote is in the place of anything.
					this.#shown.set(text, false);
				}
				this.#settle(id, text, transaction.local ? undefined : transaction, losers);
			}
		}
		this.#units = undefined;
		this.#fresh = [];
	}

	read(text: unknown): readonly DeltaOp[] | undefined {
		if (!isYText(text)) {
			return undefined;
		}
		let shown = this.#shown.get(text);
		if (shown === undefined) {
			shown = this.#withoutLosers(text) ?? false;
			this.#shown.set(text, shown);
		}
		return shown || undefined;
	}

	#withoutLosers(text: YText): DeltaOp[] | undefined {
		const id = textIdOf(text);
		const notes = id === undefined ? [] : this.notes.of(id);
		const units = notes.length > 0 ? unitsOf(text) : undefined;
		const out = units && wordConflicts(units, notes, this.notes).out;
		if (!units || !out?.size) {
			return undefined;
		}
		const alive = units.flatMap((unit, place) => (unit.alive ? [place] : []));
		let index = 0;
		return text.toDelta().flatMap(({ insert, attributes }) => {
			const letters = (insert as string).split('').filter(() => !out.has(alive[index++]!));
			return letters.length > 0 ? [{ insert: letters.join(''), attributes: attributes ?? {} }] : [];
		});
	}

	settle(text: unknown): void {
		const id = isYText(text) && !text._item?.deleted ? textIdOf(text) : undefined;
		if (id !== undefined && !this.#doc._transaction) {
			this.#own.set(id, text as YText);
			this.#settle(id, text as YText);
		}
	}

	lost(text: unknown): string | undefined {
		const id = isYText(text) ? textIdOf(text) : undefined;
		return id === undefined ? undefined : this.#lost.get(id)?.notice;
	}

	/** Take out what lost, and put a space between words that came together. */
	#settle(textId: string, text: YText, transaction?: YTransaction, lost?: Losers): void {
		const { members } = this.notes;
		const notes = this.notes.of(textId);
		const units =
			this.#doc._transaction || members.size < 2 ? undefined : this.units(text, transaction);
		if (!units) {
			return;
		}
		const { ids } = this;
		// The note about letters that are here may be what is missing.
		const isWaiting = Boolean(this.#doc.store.pendingStructs);
		const isClean = isWaiting || this.#shown.get(text) === false;
		const { out, losers, isOpen } = wordConflicts(
			units,
			isClean ? [] : this.#unfinished.read(textId, notes),
			this.notes,
		);
		if (!isClean) {
			this.#unfinished.watch(textId, isOpen ? text : undefined);
		}
		if (isWaiting) {
			this.#waiting.add(textId);
		}
		for (const [client, notice] of [...(lost ?? []), ...losers]) {
			if (ids.has(client) && !(transaction && isStillThere(units, out))) {
				this.#lost.set(textId, { notice, time: Date.now() });
			}
		}
		const { gaps } = this.notes;
		const spaces = new Set(missingSpaces(units, { ids, members, out, notes, gaps }));
		if (out.size === 0 && spaces.size === 0) {
			if (!isWaiting) {
				this.#shown.set(text, false);
			}
			return;
		}
		this.repair(() => {
			let index = indexAt(units, units.length);
			for (let place = units.length - 1; place >= 0; place--) {
				if (units[place]!.alive) {
					index--;
					if (out.has(place)) {
						text.delete(index, 1);
					} else if (spaces.has(place)) {
						text.insert(index, ' ', { ...sliceOf(text, index, index + 1)[0]?.attributes });
					}
				}
			}
		});
	}

	#noteGaps(textId: string, text: YText, transaction: YTransaction): void {
		const others = this.notes.of(textId).filter(({ client }) => !this.ids.has(client));
		const isExplained = (unit: Unit): boolean =>
			others.some(({ targets }) => targets.some((range) => isWithin(range, unit)));
		for (const unit of this.units(text, transaction) ?? []) {
			if (unit.isGone && unit.char !== '') {
				if (!isLetter(unit)) {
					this.notes.gaps.add(unit);
				} else if (!transaction.local && this.ids.has(unit.client) && !isExplained(unit)) {
					this.#letters.set(keyOf(unit), unit.char);
				} else {
					this.#letters.delete(keyOf(unit));
				}
			}
		}
		forget(this.#letters, MAX_LETTERS);
	}

	/** Another page may have taken this one's word out already, even before what it is about came. */
	#losersOf(textId: string, text: YText, transaction: YTransaction): Losers {
		const units = this.units(text, transaction) ?? [];
		const own =
			this.#fresh.length > 0
				? this.notes.of(textId).filter(({ client }) => this.ids.has(client))
				: [];
		const places = new Places(own.length > 0 ? units : []);
		const taken = new Set(own.flatMap((note) => places.of(note)));
		for (const { kind, targets } of own) {
			// These two are about the word next to them, which stays.
			for (const range of kind === 'typing' || kind === 'edge' ? [] : targets) {
				places.of(range).forEach((place) => taken.delete(place));
			}
		}
		const wasTaken = (unit: Unit, place: number): boolean =>
			unit.isGone || (!unit.alive && taken.has(place));
		if (!units.some((unit, place) => this.ids.has(unit.client) && wasTaken(unit, place))) {
			return new Map();
		}
		const were = units.map((unit, place) =>
			wasTaken(unit, place) ? { ...unit, alive: true } : unit,
		);
		return wordConflicts(were, this.notes.of(textId), this.notes).losers;
	}

	note(isTyping = false): void {
		const transaction = this.#doc._transaction;
		if (!transaction || this.#noted === transaction) {
			return;
		}
		this.#noted = transaction;
		const before = transaction.beforeState.get(this.clientID) ?? 0;
		let isAhead = false;
		for (const type of [...transaction.changed.keys()]) {
			const id = isYText(type) && !type._item?.deleted ? type._item?.id : undefined;
			if (id) {
				this.#join();
				// Nobody else can have written in a text that is only now put in the room.
				if (id.client !== this.clientID || id.clock < before) {
					isAhead = this.#noteText(keyOf(id), type as YText, transaction, isTyping) || isAhead;
				}
			}
		}
		if (!isAhead) {
			this.#ahead.finish();
		}
	}

	#join(): void {
		this.ids.add(this.clientID);
		this.notes.join(this.clientID);
	}

	/** Returns whether the letters belong to those being typed in front of a word. */
	#noteText(textId: string, text: YText, transaction: YTransaction, isTyping: boolean): boolean {
		this.#own.set(textId, text);
		if (Date.now() - (this.#lost.get(textId)?.time ?? 0) > NOTICE_TIME) {
			this.#lost.delete(textId);
		}
		const units = unitsOf(text, transaction);
		if (!units?.some(({ isNew, isGone }) => isNew || isGone)) {
			return false;
		}
		this.#breaks.note(text, units);
		this.#typed.note(units);
		for (const note of partedAgain(units, this.clientID, this.notes.of(textId))) {
			this.notes.add(textId, { ...note, kind: 'deleted' });
		}
		if (isTyping && this.#version.follow(textId, units)) {
			return false;
		}
		this.#version.finish(textId === this.#version.text?.textId ? units : undefined);
		const { clientID: client, notes } = this;
		const { gaps, members } = notes;
		const changes = wordChanges(units, {
			own: client,
			noted: notes.of(textId),
			isTyping,
			members,
			gaps,
		});
		for (const { word, targets } of [...changes.rewrites].reverse()) {
			const from = indexAt(units, word.at[0]!);
			const parts = sliceOf(text, from, from + word.text.length);
			const clock = this.clock();
			// Inside the word: next to it is where somebody else may be typing.
			const to = insertParts(text, from + 1, parts);
			const length = this.clock() - clock;
			text.delete(to, word.text.length - 1);
			text.delete(from, 1);
			if (isTyping) {
				this.#version.start(textId, text, clock, targets);
			} else {
				notes.add(textId, { kind: 'changed', client, clock, length, targets });
			}
		}
		for (const { kind, range, targets } of changes.notes) {
			if (isTyping && kind === 'changed') {
				this.#version.start(textId, text, range.clock, targets);
			} else {
				notes.add(textId, { kind, ...range, targets });
			}
		}
		this.#noteGone(textId, changes);
		if (changes.edge) {
			this.#ahead.start(textId, text, changes.edge);
		}
		return this.#ahead.follow(textId, units);
	}

	#noteGone(textId: string, gone: Pick<WordChanges, 'deleted' | 'joined'>): void {
		for (const kind of ['deleted', 'joined'] as const) {
			// A key of its own: it is not about letters that were written.
			const [client, clock] = [this.clientID, this.clock()];
			this.notes.add(textId, { kind, client, clock, length: 0, targets: gone[kind] });
		}
	}

	finish(): void {
		const open = [this.#ahead.text, this.#version.text].flatMap((item) => item ?? []);
		if (open.length === 0 || this.#doc._transaction) {
			return;
		}
		this.repair(() => {
			this.#ahead.finish();
			this.#version.finish();
		});
		for (const { textId, text } of open) {
			if (!text._item?.deleted) {
				this.#settle(textId, text);
			}
		}
	}

	#noteUndone(transaction: YTransaction): void {
		if (this.#version.text) {
			this.repair(() => this.#version.finish());
		}
		for (const type of transaction.changed.keys()) {
			const textId = isYText(type) && !type._item?.deleted ? textIdOf(type) : undefined;
			const text = type as YText;
			const units = textId === undefined ? undefined : unitsOf(text, transaction);
			if (textId === undefined || !units) {
				continue;
			}
			this.#own.set(textId, text);
			const undone = undoneWords(text, units);
			const { undoing } = transaction.origin as { undoing?: unknown };
			const spaces = undoing === true ? undoneSpaces(units, this.clientID) : [];
			if (undone.words.length + undone.deleted.length + undone.joined.length > 0) {
				this.repair(() => {
					for (const place of spaces.reverse()) {
						const index = indexAt(units, place);
						text.insert(index, ' ', { ...sliceOf(text, index, index + 1)[0]?.attributes });
					}
					this.#join();
					for (const { range, targets } of undone.words) {
						this.notes.add(textId, { kind: 'undone', ...range, targets });
					}
					this.#noteGone(textId, undone);
				});
			}
		}
	}
}

/** What each document has, and for how many sessions of this page. */
const open = new WeakMap<object, { readonly texts: RoomTexts; sessions: number }>();

/** Draws the items of a diagram that changed, for a box of that size. */
export type RedrawDiagram = (
	data: PptxSmartArtData,
	elementId: string,
	box: { width: number; height: number },
) => PptxSmartArtData;

/**
 * Keep the words of everybody in the texts of `doc` whole, until the result is called, also in a
 * diagram that a text becomes while others type in it.
 */
export function shareTexts(doc: unknown, redraw: RedrawDiagram = (data) => data): () => void {
	const key = doc as object;
	setTakeInText((element, typed) => {
		const data = element.smartArtData as PptxSmartArtData;
		try {
			const next = withTypedText(data, typed as TextSegment[]);
			const { id, width, height } = element as { id: string; width: number; height: number };
			return next.nodes === data.nodes ? next : redraw(next, id, { width, height });
		} catch {
			// Somebody wrote a diagram that is none.
			return data;
		}
	});
	const found = open.get(key) ?? { texts: new RoomTexts(doc as SharedTextDoc), sessions: 0 };
	open.set(key, found);
	setSharedTexts(key, found.texts);
	found.sessions++;
	let isOpen = true;
	return () => {
		if (isOpen && --found.sessions === 0) {
			found.texts.dispose();
			open.delete(key);
			setSharedTexts(key, undefined);
		}
		isOpen = false;
	};
}
