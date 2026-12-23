// The lists defined in a room (`definition.ts`), by number and maker (`list-index.ts`). A definition
// never changes once it is there, and undo leaves it: another person's paragraphs can be in that
// list by then. Where two people apart gave two lists one number, whoever learns of both and can
// write gives the paragraphs of the one that loses it its new number. All of them come to the same
// numbers, so it does not matter that several do so at once.
import type * as Y from 'yjs';
import type { DocumentModel } from '../model';
import type { NumberingLevelDefinition } from '../numbering-model';
import type { WordYjsCollaboration } from '../ui/yjs-collaboration';
import {
	levelsOf,
	sharedListText,
	withListDefinitions,
	type ListSource,
	type NumberedList,
} from './definition';
import { firstKey, RoomListIndex, type RoomList } from './list-index';
import { linkName, ListLinks } from './list-links';
import { renumber } from './renumber';

/** How many lists people can put in a room. */
export const MAX_ROOM_LISTS = 2000;
/** With those given a second number, and those added at once by people apart. */
const MAX_ENTRIES = 2 * MAX_ROOM_LISTS;

/** What came in for one number that several lists have. */
interface Conflict {
	/** The list the number stood for here until then. */
	was?: RoomList | undefined;
	/** The lists that came and have no other number yet. */
	arrived: RoomList[];
	/** The clock of each client before the first and after the last of them; none on joining. */
	before?: Map<number, number>;
	after?: Map<number, number>;
}

export class WordYjsLists {
	private readonly entries: Y.Map<unknown>;
	private readonly index: RoomListIndex;
	private readonly links: ListLinks;
	/** The room's list each number of this document has. */
	private readonly placed = new Map<string, RoomList>();
	/** The lists made here as they were made: a picture bullet does not go to the others. */
	private readonly made = new Map<string, readonly NumberingLevelDefinition[]>();
	/** The lists made here whose text is too large for the room. */
	private readonly tooLarge = new Set<string>();
	private readonly conflicts = new Map<string, Conflict>();
	private readonly listeners = new Set<() => void>();
	private queued = false;
	private destroyed = false;
	/** What the last install was for: nothing to do for the same again. */
	private installed: readonly unknown[] = [];

	constructor(
		private readonly room: Pick<WordYjsCollaboration, 'session' | 'fragment' | 'stories'>,
		/** The file that everybody in the room loaded. */
		private readonly file?: ListSource,
	) {
		this.entries = room.session.doc.getMap('docx:lists');
		this.index = new RoomListIndex(file, MAX_ENTRIES);
		this.links = new ListLinks(room.session.doc, (key) => {
			const list = this.index.named(key);
			const numId = this.index.place(list);
			return numId ? { numId, levels: list!.levels } : undefined;
		});
		for (const key of [...this.entries.keys()].sort()) this.index.take(key, this.entries.get(key));
		for (const numId of this.index.numbers())
			if (this.index.losers(numId).some((list) => !this.index.home(list)))
				this.conflicts.set(numId, { arrived: [] });
		this.settle();
		this.entries.observe(this.changed);
		this.links.map.observe(this.relinked);
	}

	/** Whether lists made here can go to the others now. */
	canWrite(): boolean {
		return this.room.session.canWrite();
	}

	/**
	 * Gives the others the lists of `model` that are neither the file's nor the room's. False when one
	 * of them cannot be given: the room is full, or the list is too large.
	 */
	publish(model: DocumentModel): boolean {
		if (!this.canWrite()) return true;
		this.settleSoon();
		const added: [string, string][] = [];
		let all = true;
		for (const id of Object.keys(model.numberingCatalog?.nums ?? {})) {
			if (this.index.inFile(id) || this.placed.has(id)) continue;
			const full = this.entries.size + added.length >= MAX_ROOM_LISTS;
			const text =
				full || this.tooLarge.has(id) ? undefined : sharedListText(model.numberingCatalog, id);
			if (text !== undefined) added.push([id, text]);
			else {
				all = false;
				if (!full) this.tooLarge.add(id);
			}
		}
		if (added.length)
			this.room.session.doc.transact(() => {
				for (const [id, text] of added) {
					const key = `${id}.${this.room.session.doc.clientID}`;
					const levels = levelsOf(model.numberingCatalog!, id);
					this.made.set(key, levels);
					const list = this.index.take(key, text);
					if (list && this.index.winner(id) === list) this.placed.set(id, list);
					this.entries.set(key, text);
					const name = list && linkName(model, id, levels);
					if (name) this.links.set(name, key);
				}
			}, this);
		return all;
	}

	/**
	 * `model` with the room's lists under their numbers, and its styles numbered by them as the room
	 * says; `model` itself when it is so already.
	 */
	install(model: DocumentModel): DocumentModel {
		const { index, placed } = this;
		const wanted = [index.version, model.numberingCatalog, model.paragraphStyles];
		if (wanted.every((value, at) => value === this.installed[at])) return model;
		const nums = model.numberingCatalog?.nums ?? {};
		const lists: NumberedList[] = [];
		for (const numId of index.numbers()) {
			const list = index.winner(numId);
			if (!list || (Object.hasOwn(nums, numId) && placed.get(numId) === list)) continue;
			placed.set(numId, list);
			lists.push([numId, this.made.get(firstKey(list)) ?? list.levels]);
		}
		const styles = this.links.apply(model.paragraphStyles, this.file, (numId) => {
			const list = placed.get(numId);
			if (list) return list.levels;
			return Object.hasOwn(nums, numId) && !index.inFile(numId) ? null : undefined;
		});
		const next =
			lists.length || styles !== model.paragraphStyles
				? {
						...model,
						...(lists.length && {
							numberingCatalog: withListDefinitions(model.numberingCatalog, lists),
						}),
						...(styles && { paragraphStyles: styles }),
					}
				: model;
		this.installed = [index.version, next.numberingCatalog, next.paragraphStyles];
		return next;
	}

	/** Calls `listener` when there is something to install. */
	observe(listener: () => void): () => void {
		this.listeners.add(listener);
		return () => this.listeners.delete(listener);
	}

	destroy(): void {
		this.destroyed = true;
		this.entries.unobserve(this.changed);
		this.links.map.unobserve(this.relinked);
		this.listeners.clear();
	}

	private readonly changed = (event: Y.YMapEvent<unknown>, transaction: Y.Transaction): void => {
		const { index, conflicts } = this;
		const came = new Map<string, Conflict>();
		for (const key of [...event.keysChanged].sort()) {
			const numId = key.slice(0, key.indexOf('.'));
			const was = index.winner(numId);
			const list = index.take(key, this.entries.get(key));
			if (!list) continue;
			const found = came.get(numId) ?? { was, arrived: [] };
			found.arrived.push(list);
			came.set(numId, found);
		}
		for (const [numId, { was, arrived }] of came) {
			if (!index.losers(numId).length) continue;
			const conflict = conflicts.get(numId) ?? {
				was,
				arrived: [],
				before: transaction.beforeState,
			};
			// One that has its new number already came from people who knew of both lists.
			conflict.arrived.push(...arrived.filter((list) => !index.home(list)));
			if (conflict.before) conflict.after = transaction.afterState;
			conflicts.set(numId, conflict);
		}
		this.settleSoon();
		for (const listener of this.listeners) listener();
	};

	private readonly relinked = (): void => {
		this.index.version++;
		for (const listener of this.listeners) listener();
	};

	/** Once the text of the same change is in the room and in the editor, which would undo it. */
	private settleSoon(): void {
		if (this.queued || !this.conflicts.size) return;
		this.queued = true;
		queueMicrotask(() => {
			this.queued = false;
			if (!this.destroyed) this.settle();
		});
	}

	/** Gives every list that lost its number another one, and its paragraphs with it. */
	private settle(): void {
		const { conflicts, index, entries, room } = this;
		if (!conflicts.size || !this.canWrite()) return;
		room.session.doc.transact(() => {
			for (const numId of [...conflicts.keys()].sort())
				for (const list of index.losers(numId)) {
					const key = index.home(list) ? undefined : index.homeKey(list);
					if (!key || entries.size >= MAX_ENTRIES) continue;
					index.take(key, list.text);
					entries.set(key, list.text);
				}
			renumber(room.fragment, room.stories, (numId, id) => {
				const conflict = conflicts.get(numId);
				return (conflict && index.place(this.meant(numId, conflict, id))) ?? numId;
			});
		}, this);
		conflicts.clear();
	}

	/** The list that `numId` stood for to whoever wrote it as `id`; undefined for that of now. */
	private meant(numId: string, conflict: Conflict, { client, clock }: Y.ID): RoomList | undefined {
		const { was, arrived, before, after } = conflict;
		const own = ({ maker }: RoomList) => maker === String(client);
		if (!before || !after) return this.index.at(numId).find(own);
		if (clock >= (after.get(client) ?? 0)) return undefined;
		if (clock < (before.get(client) ?? 0)) return was;
		return arrived.find(own) ?? arrived[0];
	}
}
