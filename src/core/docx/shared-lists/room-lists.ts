// The lists defined in a room (`definition.ts`). Each has an id that nobody else draws
// (`newNumId`), which its paragraphs name wherever they are; only a saved model has small numbers
// (`numbers.ts`). An entry is stored under its id and a digest of its text, so that nobody can
// change it: whoever has a definition goes on with it whatever becomes of the entry, and undo leaves
// it, as another person's paragraphs can be in that list by then. For two definitions of one id it
// takes an editor that is broken or means harm. The one with the lower digest counts then, for those
// who are in the room and for those who join it, and nobody's text is touched.
import type * as Y from 'yjs';
import type { CollabSession } from '../../collab/index';
import { sha256 } from '../../digest/sha256';
import type { DocumentModel } from '../model';
import type { NumberingLevelDefinition } from '../numbering-model';
import {
	levelsOf,
	MAX_SHARED_LIST_TEXT,
	readSharedList,
	sharedListText,
	withListDefinitions,
	type ListSource,
	type NumberedList,
	type SharedListDefinition,
} from './definition';
import { ListLinks } from './list-links';
import { isRoomListId } from './numbers';

/** How many lists people can put in a room. */
export const MAX_ROOM_LISTS = 2000;
/** With those that people apart add at once. */
const MAX_ENTRIES = 2 * MAX_ROOM_LISTS;

/** `id.digest`. */
const KEY = /^(\d+)\.([\da-f]{32})$/;
const keyOf = (id: string, text: string): string => {
	const digest = sha256(new TextEncoder().encode(text)).subarray(0, 16);
	return `${id}.${Array.from(digest, (byte) => byte.toString(16).padStart(2, '0')).join('')}`;
};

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
		for (const key of [...this.entries.keys()].sort()) this.take(key, this.entries.get(key));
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
		for (const id of Object.keys(catalog?.nums ?? {})) {
			if (this.inFile(id) || this.placed.has(id)) continue;
			const full = this.entries.size + added.length >= MAX_ROOM_LISTS;
			const text = full || this.unfit.has(id) ? undefined : sharedListText(catalog, id);
			const key = text === undefined ? '' : keyOf(id, text);
			// As the others will read it.
			if (key) this.take(key, text);
			if (!key || !this.lists.has(id)) {
				all = false;
				if (!full) this.unfit.add(id);
				continue;
			}
			const levels = levelsOf(catalog!, id);
			this.made.set(key, levels);
			if (this.lists.get(id)!.key === key) this.placed.set(id, key);
			added.push(() => {
				this.entries.set(key, text);
				this.links.add(model, id, levels);
			});
		}
		if (added.length) this.session.doc.transact(() => added.forEach((add) => add()), this);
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

	private inFile(id: string): boolean {
		return Object.hasOwn(this.file?.numberingCatalog?.nums ?? {}, id);
	}

	/** Takes in what the room has under `key`; whether that is the definition of its id from now on. */
	private take(key: string, text: unknown): boolean {
		const id = KEY.exec(key)?.[1];
		if (!id || !isRoomListId(id) || this.inFile(id)) return false;
		const known = this.lists.get(id);
		// Nothing is read for one that is known, whatever the entry became.
		if (known ? known.key <= key : this.lists.size >= MAX_ENTRIES) return false;
		if (typeof text !== 'string' || text.length > MAX_SHARED_LIST_TEXT || keyOf(id, text) !== key)
			return false;
		const definition = readSharedList(text);
		if (!definition) return false;
		this.lists.set(id, { ...definition, key });
		this.version++;
		return true;
	}

	private readonly changed = ({ keysChanged }: Y.YMapEvent<unknown>): void => {
		let news = false;
		for (const key of keysChanged) if (this.take(key, this.entries.get(key))) news = true;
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
