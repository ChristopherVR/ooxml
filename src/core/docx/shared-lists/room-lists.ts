// The lists defined in a room (`definition.ts`). Each has an id drawn at random
// (`newNumId`), which its paragraphs name wherever they are; only a saved model has small numbers
// (`numbers.ts`). The key of an entry is its id and its whole text, so that nobody can change it:
// whoever has a definition goes on with it even when the entry is deleted, and undo leaves it, as
// another person's paragraphs can be in that list by then. For two definitions of one id it takes two
// people apart who draw the same one of 2^30, or an editor that is broken or means harm. The one whose
// key sorts first counts then, for those who are in the room and for those who join it, and nobody's
// text is touched.
import type * as Y from 'yjs';
import type { CollabSession } from '../../collab/index';
import type { DocumentModel } from '../model';
import { canBeRoomList } from '../numbering-editing';
import type { NumberingLevelDefinition } from '../numbering-model';
import {
	levelsOf,
	readSharedList,
	sharedListText,
	withListDefinitions,
	type ListSource,
	type NumberedList,
	type SharedListDefinition,
} from './definition';
import { isInFile, undefinedListsOf } from './file-lists';
import { ListLinks } from './list-links';
import { namedLists } from './walk';

/** How many lists people can put in a room. */
export const MAX_ROOM_LISTS = 2000;
/** With those that people apart add at once. */
const MAX_ENTRIES = 2 * MAX_ROOM_LISTS;

interface RoomList extends SharedListDefinition {
	readonly key: string;
}

export class WordYjsLists {
	private readonly entries: Y.Map<unknown>;
	private readonly links: ListLinks;
	/** The definition that counts for each id. */
	private readonly lists = new Map<string, RoomList>();
	/** The key of the definition that each id has in this document. */
	private readonly placed = new Map<string, string>();
	/** The lists made here as they were made: a picture bullet does not go to the others. */
	private readonly made = new Map<string, readonly NumberingLevelDefinition[]>();
	/** The lists made here that cannot go to the others, such as one that is too large. */
	private readonly unfit = new Set<string>();
	private readonly listeners = new Set<() => void>();
	/** The lists that each block names: few of them are new from one call to the next. */
	private readonly named = new WeakMap<object, ReadonlySet<number>>();
	/** Changes with every list and link that comes in. */
	private version = 0;
	/** What the last install was for: nothing to do for the same again. */
	private installed: readonly unknown[] = [];

	constructor(
		private readonly session: Pick<CollabSession, 'doc' | 'canWrite'>,
		/** The file that everybody in the room loaded. */
		private readonly file?: ListSource,
	) {
		this.entries = session.doc.getMap('docx:lists');
		this.links = new ListLinks(session.doc, file, (id) => this.lists.get(id)?.levels);
		// Sorted, so that everybody who joins a room with too many takes the same ones.
		for (const key of [...this.entries.keys()].sort()) this.take(key);
		this.entries.observe(this.changed);
		this.links.map.observe(this.relinked);
	}

	/** Whether lists made here can go to the others now. */
	canWrite(): boolean {
		return this.session.canWrite();
	}

	/**
	 * Gives the others the lists of `model` that are neither the file's nor the room's. False when one
	 * of them cannot be given: the room is full, or the list is too large.
	 */
	publish(model: DocumentModel): boolean {
		if (!this.canWrite()) return true;
		const { numberingCatalog: catalog } = model;
		const added: (() => void)[] = [];
		let all = true;
		let linked = true;
		for (const id of Object.keys(catalog?.nums ?? {})) {
			if (isInFile(this.file, id) || this.placed.has(id)) continue;
			// What is no list takes no room from one.
			const full = this.lists.size >= MAX_ROOM_LISTS;
			const text = full || this.unfit.has(id) ? undefined : sharedListText(catalog, id);
			const key = text === undefined ? '' : `${id}.${text}`;
			// As the others will read it.
			if (key) this.take(key);
			if (!key || !this.lists.has(id)) {
				all = false;
				if (!full) this.unfit.add(id);
				continue;
			}
			const levels = levelsOf(catalog!, id);
			this.made.set(key, levels);
			if (this.lists.get(id)!.key === key) this.placed.set(id, key);
			// It came with the text that started the room.
			if (this.entries.has(key)) continue;
			added.push(() => {
				this.entries.set(key, true);
				if (!this.links.add(model, id, levels)) linked = false;
			});
		}
		if (added.length) this.session.doc.transact(() => added.forEach((add) => add()), this);
		// A style of `model` has another list in the room, which it gets here too.
		if (!linked) this.relinked();
		return all;
	}

	/**
	 * `model` with the room's lists, and its styles numbered by them as the room says; `model` itself
	 * when it is so already.
	 */
	install(model: DocumentModel): DocumentModel {
		const wanted = [this.version, model.numberingCatalog, model.paragraphStyles];
		if (wanted.every((value, at) => value === this.installed[at])) return model;
		const nums = model.numberingCatalog?.nums ?? {};
		const lists: NumberedList[] = [];
		for (const [id, { key, levels }] of this.lists) {
			if (Object.hasOwn(nums, id) && this.placed.get(id) === key) continue;
			this.placed.set(id, key);
			lists.push([id, this.made.get(key) ?? levels]);
		}
		const styles = this.links.apply(model.paragraphStyles);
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
		this.installed = [this.version, next.numberingCatalog, next.paragraphStyles];
		return next;
	}

	/**
	 * The lists that the text of `model` names and that have no definition here, other than those the
	 * file names without one: they were made by somebody whose definition did not come.
	 */
	missing(model: DocumentModel): ReadonlySet<string> {
		const { blocks, numberingCatalog, ...rest } = model;
		const inFile = undefinedListsOf(this.file);
		const missing = new Set<string>();
		const look = (ids: ReadonlySet<number>): void => {
			for (const number of ids) {
				const id = String(number);
				// Zero is no list.
				if (number !== 0 && !Object.hasOwn(numberingCatalog?.nums ?? {}, id) && !inFile.has(id))
					missing.add(id);
			}
		};
		look(namedLists(rest));
		for (const block of blocks) {
			let ids = this.named.get(block);
			if (!ids) this.named.set(block, (ids = namedLists(block)));
			look(ids);
		}
		return missing;
	}

	/** Calls `listener` when there is something to install. */
	observe(listener: () => void): () => void {
		this.listeners.add(listener);
		return () => this.listeners.delete(listener);
	}

	destroy(): void {
		this.entries.unobserve(this.changed);
		this.links.map.unobserve(this.relinked);
		this.listeners.clear();
	}

	/** Takes in the entry `key`; whether that is the definition of its id from now on. */
	private take(key: string): boolean {
		const end = key.indexOf('.');
		const id = key.slice(0, end);
		// Not so for an id that the file only names: no editor gives that to another list.
		if (!canBeRoomList(id) || isInFile(this.file, id)) return false;
		const known = this.lists.get(id);
		// Nothing is read for one that is known.
		if (known ? known.key <= key : this.lists.size >= MAX_ENTRIES) return false;
		const definition = readSharedList(key.slice(end + 1));
		if (!definition) return false;
		this.lists.set(id, { ...definition, key });
		this.version++;
		return true;
	}

	private readonly changed = ({ keysChanged }: Y.YMapEvent<unknown>): void => {
		let news = false;
		for (const key of keysChanged) if (this.entries.has(key) && this.take(key)) news = true;
		if (news) this.tell();
	};

	private readonly relinked = (): void => {
		this.version++;
		this.tell();
	};

	private tell(): void {
		for (const listener of this.listeners) listener();
	}
}
