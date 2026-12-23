// Two people who are apart can draw the same number for two lists. Both lists stay, and everybody
// has the same numbers for them.
import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';
import type { CollabSession } from '../../collab/index';
import { SharedList } from '../ui/yjs-shared-list';
import { createDocument, resolveNumberingLevel, type DocumentModel } from '../index';
import { WordYjsLists } from './room-lists';

const NUMBER = 5;
type Attributes = Record<string, string | number | object>;
interface Person {
	doc: Y.Doc;
	body: Y.XmlFragment;
	lists: WordYjsLists;
	/** Writes a paragraph of `text` in list `numId`. */
	write(text: string, numId?: number): void;
	/** Makes list `numId`, whose items start with `lvlText`. */
	make(lvlText: string, numId?: number): void;
	/** Each paragraph with its marker. */
	read(): string[];
}

const catalogOf = (lvlText: string, numId: number): DocumentModel => ({
	...createDocument(),
	numberingCatalog: {
		abstractNums: {
			'0': { id: '0', levels: { 0: { level: 0, start: 1, numFmt: 'bullet', lvlText } } },
		},
		nums: { [numId]: { id: String(numId), abstractNumId: '0' } },
		warnings: [],
	},
});

function person(
	clientID: number,
	from?: Person,
	options: { viewer?: boolean; file?: string } = {},
): Person {
	const doc = new Y.Doc();
	doc.clientID = clientID;
	if (from) Y.applyUpdate(doc, Y.encodeStateAsUpdate(from.doc));
	const body = doc.getXmlFragment('docx:body');
	const session = { doc, canWrite: () => !options.viewer } as unknown as CollabSession;
	const stories = [new SharedList(doc.getMap('docx:attributes'), 'noteParts', body)];
	const file = options.file ? catalogOf(options.file, NUMBER) : undefined;
	const lists = new WordYjsLists({ session, fragment: body, stories }, file);
	return {
		doc,
		body,
		lists,
		write(text, numId = NUMBER) {
			const paragraph = new Y.XmlElement<Attributes>('paragraph');
			paragraph.setAttribute('numId', numId);
			paragraph.setAttribute('text', text);
			body.push([paragraph as unknown as Y.XmlElement]);
		},
		make: (lvlText, numId = NUMBER) => void lists.publish(catalogOf(lvlText, numId)),
		read() {
			const { numberingCatalog } = lists.install(file ?? createDocument());
			return body.toArray().map((node) => {
				const element = node as Y.XmlElement;
				const numId = String(element.getAttribute('numId'));
				return `${numberingCatalog && resolveNumberingLevel(numberingCatalog, numId, 0)?.lvlText} ${element.getAttribute('text')}`;
			});
		},
	};
}

/** Gives each what the others have, and lets them put it right, until nothing more comes. */
async function meet(...people: Person[]): Promise<void> {
	for (let round = 0; round < 3; round++) {
		const updates = people.map(({ doc }) => Y.encodeStateAsUpdate(doc));
		for (const { doc } of people) for (const update of updates) Y.applyUpdate(doc, update);
		await Promise.resolve();
	}
}
const numbersOf = ({ body }: Person) =>
	body.toArray().map((node) => Number((node as Y.XmlElement).getAttribute('numId')));

describe('two lists that got one number', () => {
	it('both stay, the same for everybody and for who joins later', async () => {
		const [ada, bob] = [person(10), person(20)];
		ada.make('A');
		ada.write('one');
		bob.make('B');
		bob.write('two');
		await meet(ada, bob);
		expect(ada.read().sort()).toEqual(['A one', 'B two']);
		expect(bob.read()).toEqual(ada.read());
		expect(numbersOf(bob)).toEqual(numbersOf(ada));
		expect(person(30, ada).read()).toEqual(ada.read());
	});

	it('are told apart when they look the same', async () => {
		const [ada, bob] = [person(10), person(20)];
		ada.make('A');
		ada.write('one');
		bob.make('A');
		bob.write('two');
		await meet(ada, bob);
		expect(new Set(numbersOf(ada)).size).toBe(2);
		expect(numbersOf(bob)).toEqual(numbersOf(ada));
	});

	it('keep the items that others added to them', async () => {
		const [ada, bob] = [person(10), person(20)];
		ada.make('A');
		bob.make('B');
		bob.write('two');
		const [dan, eve] = [person(30, ada), person(40, bob)];
		dan.write('three');
		eve.write('four');
		await meet(ada, dan);
		await meet(bob, eve);
		await meet(ada, bob, dan, eve);
		for (const each of [ada, bob, dan, eve])
			expect(each.read().sort()).toEqual(['A three', 'B four', 'B two']);
	});

	it('stay apart when a third one gets the number too', async () => {
		const [ada, bob, eve] = [person(20), person(30), person(10)];
		for (const [each, mark] of [
			[ada, 'A'],
			[bob, 'B'],
			[eve, 'E'],
		] as const) {
			each.make(mark);
			each.write(mark);
		}
		await meet(ada, bob);
		await meet(ada, bob, eve);
		for (const each of [ada, bob, eve]) expect(each.read().sort()).toEqual(['A A', 'B B', 'E E']);
	});

	it('are put right for a reader by the next person who can write', async () => {
		const [ada, bob] = [person(10), person(20)];
		ada.make('A');
		ada.write('one');
		bob.make('B');
		bob.write('two');
		const reader = person(30, undefined, { viewer: true });
		for (const { doc } of [ada, bob]) Y.applyUpdate(reader.doc, Y.encodeStateAsUpdate(doc));
		await Promise.resolve();
		expect(numbersOf(reader)).toEqual([NUMBER, NUMBER]);
		const eve = person(40, reader);
		await meet(reader, eve);
		expect(eve.read().sort()).toEqual(['A one', 'B two']);
		expect(reader.read()).toEqual(eve.read());
	});

	it('leave the number to the list of the file', async () => {
		const [ada, bob] = [person(10, undefined, { file: 'F' }), person(20)];
		ada.write('one');
		bob.make('B');
		bob.write('two');
		await meet(ada, bob);
		expect(ada.read().sort()).toEqual(['B two', 'F one']);
	});

	it('are told apart in notes, text boxes and earlier formats', async () => {
		const [ada, bob] = [person(10), person(20)];
		ada.make('A');
		bob.make('B');
		const numbering = { numId: NUMBER, level: 0 };
		const paragraph = { type: 'paragraph', runs: [{ text: '"numbering":{"numId":5' }], numbering };
		const image = new Y.XmlElement<Attributes>('image');
		image.setAttribute('textBoxContent', JSON.stringify({ blocks: [paragraph] }));
		image.setAttribute('formatRevision', { numbering: { level: 0, numId: NUMBER } });
		bob.body.push([image as unknown as Y.XmlElement]);
		const notes = { footnotes: [{ id: '1', blocks: [paragraph] }] };
		bob.doc.getMap('docx:attributes').set('noteParts', JSON.stringify(notes));
		await meet(ada, bob);
		const key = [...ada.doc.getMap('docx:lists').keys()].find((each) => each.endsWith('.20-5'))!;
		const home = Number(key.split('.')[0]);
		const moved = { ...paragraph, numbering: { numId: home, level: 0 } };
		for (const { doc, body } of [ada, bob]) {
			const [element] = body.toArray() as Y.XmlElement<Attributes>[];
			expect(JSON.parse(element!.getAttribute('textBoxContent') as string).blocks).toEqual([moved]);
			expect(element!.getAttribute('formatRevision')).toEqual({
				numbering: { level: 0, numId: home },
			});
			const { footnotes } = JSON.parse(doc.getMap('docx:attributes').get('noteParts') as string);
			expect(footnotes[0].blocks).toEqual([moved]);
		}
	});

	it('leave what is written in the list that kept the number since', async () => {
		const [ada, bob] = [person(10), person(20)];
		ada.make('A');
		bob.make('B');
		await meet(ada, bob);
		bob.write('two');
		await meet(ada, bob);
		expect(bob.read()).toEqual(['A two']);
		expect(ada.read()).toEqual(['A two']);
	});
});
