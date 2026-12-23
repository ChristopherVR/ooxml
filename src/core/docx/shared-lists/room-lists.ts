// The lists defined in a room (`definition.ts`), by `numId`. A definition never changes once
// it is there, and undo leaves it: another person's paragraphs can be in that list by then.
import type * as Y from 'yjs';
import type { CollabSession } from '../../collab/index';
import type { DocumentModel } from '../model';
import type { NumberingCatalog } from '../numbering-model';
import {
	isSharedListId,
	readSharedList,
	sharedListText,
	withSharedLists,
	type SharedListDefinition,
} from './definition';

/** How many lists a room takes, and an editor from it. */
export const MAX_ROOM_LISTS = 2000;

export class WordYjsLists {
	private readonly entries: Y.Map<unknown>;
	/** What each text of the room was read as, so that one that is no list is refused only once. */
	private readonly read = new Map<
		string,
		{ text: unknown; definition: SharedListDefinition | undefined }
	>();
	/** The lists made here whose text is too large for the room. */
	private readonly tooLarge = new Set<string>();

	constructor(private readonly session: CollabSession) {
		this.entries = session.doc.getMap('docx:lists');
	}

	/** Whether lists made here can go to the others now. */
	canWrite(): boolean {
		return this.session.canWrite();
	}

	/**
	 * Gives the others the lists of `model` that are not in `source`, the file they loaded too. False
	 * when one of them cannot be given: the room is full, or the list is too large.
	 */
	publish(model: DocumentModel, source: NumberingCatalog | undefined): boolean {
		if (!this.canWrite()) return true;
		const added: [string, string][] = [];
		let all = true;
		for (const id of Object.keys(model.numberingCatalog?.nums ?? {})) {
			if ((source && Object.hasOwn(source.nums, id)) || this.entries.has(id)) continue;
			const full = this.entries.size + added.length >= MAX_ROOM_LISTS;
			const text = full || this.tooLarge.has(id) ? undefined : sharedListText(model, id);
			if (text !== undefined) added.push([id, text]);
			else {
				all = false;
				if (!full) this.tooLarge.add(id);
			}
		}
		if (added.length)
			this.session.doc.transact(() => {
				for (const [id, text] of added) this.entries.set(id, text);
			}, this);
		return all;
	}

	/** `model` with the room's lists it does not have; `model` itself when it has them all. */
	install(model: DocumentModel): DocumentModel {
		const nums = model.numberingCatalog?.nums ?? {};
		const lists: [string, SharedListDefinition][] = [];
		let left = MAX_ROOM_LISTS;
		for (const [id, text] of this.entries.entries()) {
			if (left-- <= 0) break;
			if (Object.hasOwn(nums, id) || !isSharedListId(id)) continue;
			const definition = this.definitionOf(id, text);
			if (definition) lists.push([id, definition]);
		}
		return withSharedLists(model, lists);
	}

	private definitionOf(id: string, text: unknown): SharedListDefinition | undefined {
		const known = this.read.get(id);
		if (known && known.text === text) return known.definition;
		// Only for a room whose entries are taken out and put in again and again.
		if (!known && this.read.size >= MAX_ROOM_LISTS) this.read.clear();
		const definition = readSharedList(text);
		this.read.set(id, { text, definition });
		return definition;
	}

	observe(listener: () => void): () => void {
		this.entries.observe(listener);
		return () => this.entries.unobserve(listener);
	}
}
