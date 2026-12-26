import * as Y from 'yjs';
import { RoomStories } from '../../../docx/shared-content';
import { SharedList } from '../../../docx/ui/yjs-shared-list';
import type { SecurityCase } from '../case';

const NOTE = {
	id: '2',
	blocks: [{ type: 'paragraph', id: 'p', runs: [{ text: 'note' }] }],
};

/** One person in a room with one footnote, whose text is shared letter by letter. */
function room() {
	const doc = new Y.Doc();
	doc.clientID = 1;
	const body = doc.getXmlFragment('body');
	const reference = new Y.XmlElement('noteReference');
	reference.setAttribute('kind', 'footnote');
	reference.setAttribute('id', '2');
	body.insert(0, [reference]);
	const attributes = doc.getMap('attributes');
	attributes.set('noteParts', JSON.stringify({ footnotes: [NOTE] }));
	const list = new SharedList(attributes, 'noteParts', body, new RoomStories(doc));
	const type = (text: string) => {
		const before = list.value();
		const parts = JSON.parse(String(before)) as { footnotes: (typeof NOTE)[] };
		parts.footnotes[0]!.blocks.at(-1)!.runs.push({ text });
		const after = JSON.stringify(parts);
		list.prepare(before, after);
		list.store(before, after);
	};
	type('!');
	const name = [...doc.share.keys()].find((key) => key.startsWith('docx:story:'))!;
	const paragraph = doc.getXmlFragment(name).get(0) as Y.XmlElement;
	const read = () => {
		list.settle();
		const parts = JSON.parse(String(list.value())) as { footnotes: (typeof NOTE)[] };
		return parts.footnotes[0]!.blocks.at(-1)!
			.runs.map((run) => run.text)
			.join('');
	};
	return { doc, attributes, paragraph, type, read };
}

const LEVELS = 20_000;
const deep = '{"a":'.repeat(LEVELS) + '1' + '}'.repeat(LEVELS);
type Room = ReturnType<typeof room>;
const inputs: Record<string, (room: Room) => void> = {
	'the list': ({ attributes }) =>
		attributes.set(
			'noteParts',
			String(attributes.get('noteParts')).replace('"runs"', `"more":${deep},"runs"`),
		),
	'a paragraph': ({ paragraph }) => paragraph.setAttribute('more', deep),
	'an object': ({ paragraph }) =>
		(paragraph.get(0) as Y.XmlText).insertEmbed(0, { object: `{"image":${deep}}` }),
};

export const cases: readonly SecurityCase[] = [
	{
		name: 'values nested without end in a shared Word note never throw',
		limits: { ms: 1_000, heapMb: 96 },
		run() {
			return Object.entries(inputs).map(([name, put]) => {
				const person = room();
				put(person);
				person.type('?');
				return `${name}: ${person.read()}`;
			});
		},
		expected: ['the list: note!?', 'a paragraph: note!?', 'an object: note!?'],
	},
	{
		name: 'a shared Word note of many formats is written in one pass',
		// Up to 3.2 s on a busy CI runner; before the fix 19.6 s on a fast computer.
		limits: { ms: 8_000, heapMb: 256 },
		run() {
			const { paragraph, type, read } = room();
			const text = paragraph.get(0) as Y.XmlText;
			const size = 40_000;
			const letters = Array.from({ length: size }, (_, at) => ({
				insert: 'x',
				attributes: at % 2 ? {} : { bold: 'true' },
			}));
			text.applyDelta(letters, { sanitize: false });
			type('?');
			return read().length;
		},
		expected: 40_006,
	},
];
