// The lists defined in a room (`shared-numbering.ts`), by `numId`. A definition never changes once
// it is there, and undo leaves it: another person's paragraphs can be in that list by then.
import type * as Y from 'yjs';
import type { CollabSession } from '../../collab/index';
import type { DocumentModel } from '../model';
import type { NumberingCatalog } from '../numbering-model';
import { sharedListText, withSharedList } from '../shared-numbering';

/** How many lists a room takes, and an editor from it. */
export const MAX_ROOM_LISTS = 2000;

export class WordYjsLists {
	private readonly entries: Y.Map<unknown>;
	constructor(private readonly session: CollabSession) {
		this.entries = session.doc.getMap('docx:lists');
	}

	/** Gives the others the lists of `model` that are not in `source`, the file they loaded too. */
	publish(model: DocumentModel, source: NumberingCatalog | undefined): void {
		if (!this.session.canWrite()) return;
		const added: [string, string][] = [];
		for (const id of Object.keys(model.numberingCatalog?.nums ?? {})) {
			if (this.entries.size + added.length >= MAX_ROOM_LISTS) break;
			if ((source && Object.hasOwn(source.nums, id)) || this.entries.has(id)) continue;
			const text = sharedListText(model, id);
			if (text !== undefined) added.push([id, text]);
		}
		if (!added.length) return;
		this.session.doc.transact(() => {
			for (const [id, text] of added) this.entries.set(id, text);
		}, this);
	}

	/** `model` with the room's lists it does not have; `model` itself when it has them all. */
	install(model: DocumentModel): DocumentModel {
		let next = model;
		let left = MAX_ROOM_LISTS;
		for (const [id, text] of this.entries.entries()) {
			if (left-- <= 0) break;
			next = withSharedList(next, id, text);
		}
		return next;
	}

	observe(listener: () => void): () => void {
		this.entries.observe(listener);
		return () => this.entries.unobserve(listener);
	}
}
