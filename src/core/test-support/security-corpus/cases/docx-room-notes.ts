import * as Y from 'yjs';
import { SharedList } from '../../../docx/ui/yjs-shared-list';
import type { SecurityCase } from '../case';

const note = (id: string) => ({ id, blocks: [{ type: 'paragraph', runs: [{ text: id }] }] });

// What a hostile peer can put in the maps that hold a room's notes. Before the fix the first input
// grew by a note at each settle, for as long as the room was open, and the others threw.
const inputs: Record<string, { parts: unknown; records: Record<string, unknown> }> = {
	'a record of another note': {
		parts: { footnotes: [note('1')] },
		records: { 'footnotes:5': note('9') },
	},
	'a record of no kind': {
		parts: { footnotes: [note('1')] },
		records: { 'comments:5': note('5'), undefined: note('5') },
	},
	'one id twice': {
		parts: { footnotes: [note('1'), { ...note('1'), blocks: [] }] },
		records: { 'footnotes:1': note('1') },
	},
	'no list': { parts: { footnotes: 5 }, records: { 'footnotes:5': note('5') } },
	'no notes': { parts: { footnotes: [null, 5, {}] }, records: { 'footnotes:5': note('5') } },
};

export const cases: readonly SecurityCase[] = [
	{
		name: 'malformed notes in a shared Word document settle at once and never throw',
		limits: { ms: 1_000, heapMb: 64 },
		run() {
			return Object.entries(inputs).map(([name, { parts, records }]) => {
				const doc = new Y.Doc();
				const body = doc.getXmlFragment('body');
				const reference = new Y.XmlElement('noteReference');
				reference.setAttribute('kind', 'footnote');
				reference.setAttribute('id', '5');
				body.insert(0, [reference]);
				const attributes = doc.getMap('attributes');
				attributes.set('noteParts', JSON.stringify(parts));
				const shared = doc.getMap<string>('docx:notes');
				for (const [key, value] of Object.entries(records)) shared.set(key, JSON.stringify(value));
				const notes = new SharedList(attributes, 'noteParts', body);
				notes.settle();
				let writes = 0;
				doc.on('update', () => writes++);
				for (let round = 0; round < 20; round++) notes.settle();
				const { footnotes } = JSON.parse(String(attributes.get('noteParts')));
				return `${name}: ${footnotes.map(({ id }: { id: string }) => id).join()}, ${writes} writes`;
			});
		},
		expected: [
			'a record of another note: 1, 0 writes',
			'a record of no kind: 1, 0 writes',
			'one id twice: 1, 0 writes',
			'no list: 5, 0 writes',
			'no notes: 5, 0 writes',
		],
	},
	{
		name: 'malformed page setup in a shared Word document settles at once and never throws',
		limits: { ms: 1_000, heapMb: 64 },
		run() {
			const records: Record<string, unknown>[] = [
				// One section under the name of another: it would come back at each settle.
				{ 'ends:a': { id: 'a', endsAtBlockId: 'b' } },
				{ 'page:': { id: '', pageWidthTwips: 'wide' }, 'columns:': { id: '', columns: null } },
				{ 'x:': { id: '', pageWidthTwips: 5 } },
			];
			return records.map((entries) => {
				const doc = new Y.Doc();
				const attributes = doc.getMap('attributes');
				attributes.set('sections', JSON.stringify([null, 5, { endsAtBlockId: 'z' }]));
				const shared = doc.getMap<string>('docx:sections');
				for (const [key, value] of Object.entries(entries)) shared.set(key, JSON.stringify(value));
				const layout = new SharedList(attributes, 'sections', doc.getXmlFragment('body'));
				layout.settle();
				let writes = 0;
				doc.on('update', () => writes++);
				for (let round = 0; round < 20; round++) layout.settle();
				const sections = JSON.parse(String(attributes.get('sections')));
				const widths = sections.map(
					(section: { pageWidthTwips: unknown }) => typeof section.pageWidthTwips,
				);
				return `${widths.join()}, ${writes} writes`;
			});
		},
		expected: ['number,number, 0 writes', 'number, 0 writes', 'number, 0 writes'],
	},
];
