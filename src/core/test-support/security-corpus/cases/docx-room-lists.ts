import * as Y from 'yjs';
import type { CollabSession } from '../../../collab';
import { createDocument } from '../../../docx';
import { WordYjsLists } from '../../../docx/shared-lists/index';
import type { SecurityCase } from '../case';

const level = { level: 0, start: 1, numFmt: 'decimal', lvlText: '%1.' };
/** A definition of the largest size with two levels of one number: only its last check refuses it. */
const refused = JSON.stringify({ levels: [level, level], more: Array(15_000).fill(0) });

export const cases: readonly SecurityCase[] = [
	{
		// Each install read what it had refused before again, and copied all lists for each new one.
		name: 'a room full of list definitions is installed in one copy and refused ones are read once',
		limits: { ms: 3_000, heapMb: 256 },
		run() {
			const doc = new Y.Doc();
			const map = doc.getMap('docx:lists');
			doc.transact(() => {
				for (let id = 1; id <= 1_000; id++) map.set(`${id}.1`, JSON.stringify({ levels: [level] }));
				for (let id = 1_001; id <= 1_900; id++) map.set(`${id}.1`, refused);
			});
			const session = { doc, canWrite: () => true } as unknown as CollabSession;
			const fragment = doc.getXmlFragment('docx:body');
			const lists = new WordYjsLists({ session, fragment, stories: [] });
			let model = lists.install(createDocument());
			const installed = Object.keys(model.numberingCatalog?.nums ?? {}).length;
			for (let round = 0; round < 50; round++) model = lists.install({ ...model });
			return { installed, now: Object.keys(model.numberingCatalog?.nums ?? {}).length };
		},
		expected: { installed: 1_000, now: 1_000 },
	},
];
