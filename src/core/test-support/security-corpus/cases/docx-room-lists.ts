import * as Y from 'yjs';
import type { CollabSession } from '../../../collab';
import { createDocument } from '../../../docx';
import { WordYjsLists } from '../../../docx/shared-lists/index';
import type { SecurityCase } from '../case';

const level = { level: 0, start: 1, numFmt: 'decimal', lvlText: '%1.' };
/** A definition of the largest size with two levels of one number: only its last check refuses it. */
const refused = JSON.stringify({ levels: [level, level], more: Array(15_000).fill(0) });

/** The first id of a list of a room. */
const FIRST = 2 ** 30;
const sessionOf = (doc: Y.Doc) => ({ doc, canWrite: () => true }) as unknown as CollabSession;

export const cases: readonly SecurityCase[] = [
	{
		// Each install read what it had refused before again, and copied all lists for each new one.
		name: 'a room full of list definitions is installed in one copy and refused ones are read once',
		limits: { ms: 3_000, heapMb: 256 },
		run() {
			const doc = new Y.Doc();
			const map = doc.getMap('docx:lists');
			doc.transact(() => {
				const text = JSON.stringify({ levels: [level] });
				for (let id = 1; id <= 1_000; id++) map.set(`${FIRST + id}.${text}`, true);
				for (let id = 1_001; id <= 1_900; id++) map.set(`${FIRST + id}.${refused}`, true);
			});
			const lists = new WordYjsLists(sessionOf(doc));
			let model = lists.install(createDocument());
			const installed = Object.keys(model.numberingCatalog?.nums ?? {}).length;
			for (let round = 0; round < 50; round++) model = lists.install({ ...model });
			return { installed, now: Object.keys(model.numberingCatalog?.nums ?? {}).length };
		},
		expected: { installed: 1_000, now: 1_000 },
	},
	{
		// The text of others was given other numbers for each entry that claimed the id of its list.
		name: 'a list that hundreds of entries claim is read once for each change and moves nobody',
		limits: { ms: 3_000, heapMb: 256 },
		run() {
			const doc = new Y.Doc();
			const map = doc.getMap('docx:lists');
			const text = JSON.stringify({ levels: [level] });
			const key = `${FIRST}.${text}`;
			map.set(key, true);
			const lists = new WordYjsLists(sessionOf(doc));
			let told = 0;
			lists.observe(() => told++);
			for (let index = 0; index < 5_000; index++) {
				// Before the entry that is known in the order that decides, but no lists.
				if (index < 500) map.set(`${FIRST}.${' '.repeat(index + 1)}${refused}`, true);
				map.set(key, index);
			}
			map.delete(key);
			const { numberingCatalog } = lists.install(createDocument());
			return { told, lists: Object.keys(numberingCatalog?.nums ?? {}) };
		},
		expected: { told: 0, lists: [String(FIRST)] },
	},
];
