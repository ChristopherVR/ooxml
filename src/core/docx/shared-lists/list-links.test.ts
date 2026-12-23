// Everybody in a room has the same list for each heading and each list style, whatever came first.
import { expect, it } from 'vitest';
import * as Y from 'yjs';
import type { CollabSession } from '../../collab/index';
import {
	createDocument,
	createListDefinition,
	headingListLevels,
	linkStylesToList,
	resolveNumberingLevel,
	type DocumentModel,
	type HeadingListKind,
} from '../index';
import type { ParagraphStyleDefinition } from '../model-paragraph';
import type { NumberingLevelDefinition } from '../numbering-model';
import { sharedNumbering, type ListSource } from './definition';
import { WordYjsLists } from './room-lists';

const HEADINGS = Array.from({ length: 9 }, (_, index) => ({
	id: `Heading${index + 1}`,
	name: `heading ${index + 1}`,
	formatting: {},
}));
const LISTED = { id: 'ListNumber', name: 'List Number', formatting: {} };
const documentWith = (
	styles: ParagraphStyleDefinition[] = [...HEADINGS, LISTED],
): DocumentModel => ({
	...createDocument(),
	paragraphStyles: {
		docDefaults: {},
		styles: Object.fromEntries(styles.map((style) => [style.id, style])),
		warnings: [],
	},
});

class Person {
	readonly doc = new Y.Doc();
	readonly lists: WordYjsLists;
	model: DocumentModel;

	constructor(clientID: number, from?: Person, file?: DocumentModel) {
		this.doc.clientID = clientID;
		if (from) Y.applyUpdate(this.doc, Y.encodeStateAsUpdate(from.doc));
		const session = { doc: this.doc, canWrite: () => true } as unknown as CollabSession;
		const source: ListSource | undefined = file && {
			numberingCatalog: file.numberingCatalog,
			paragraphStyles: file.paragraphStyles,
		};
		this.lists = new WordYjsLists(session, source);
		this.model = this.lists.install(file ?? documentWith());
		this.lists.observe(() => (this.model = this.lists.install(this.model)));
	}

	/** Makes lists whose levels number the styles they name. */
	choose(...lists: (readonly NumberingLevelDefinition[])[]): void {
		for (const levels of lists) {
			const known = sharedNumbering(this.model.numberingCatalog);
			const { catalog, numId } = createListDefinition(known, levels);
			const styles = linkStylesToList(this.model.paragraphStyles, levels, numId)!;
			this.model = { ...this.model, numberingCatalog: catalog, paragraphStyles: styles };
		}
		this.lists.publish(this.model);
	}

	headings(kind: HeadingListKind): void {
		this.choose(headingListLevels(kind));
	}

	/** What stands before each of `styles`, without the numbers in it. */
	marks(...styles: string[]): (string | undefined)[] {
		return styles.map((id) => {
			const { numbering } = this.model.paragraphStyles!.styles[id]!;
			const { numberingCatalog } = this.model;
			if (!numbering || !numberingCatalog) return undefined;
			const level = resolveNumberingLevel(numberingCatalog, `${numbering.numId}`, numbering.level);
			return level && `${level.numFmt} ${level.lvlText}`;
		});
	}
}
async function meet(...people: Person[]): Promise<void> {
	for (let round = 0; round < 3; round++) {
		const updates = people.map(({ doc }) => Y.encodeStateAsUpdate(doc));
		for (const { doc } of people) for (const update of updates) Y.applyUpdate(doc, update);
		await Promise.resolve();
	}
}
const marksOf = (kind: HeadingListKind) =>
	headingListLevels(kind).map(({ numFmt, lvlText }) => `${numFmt} ${lvlText}`);
const ALL = HEADINGS.map(({ id }) => id);
const ONE = 'article';
const TWO = 'roman';

it('gives all headings one list when two people choose one at once', async () => {
	const [ada, bob] = [new Person(10), new Person(20)];
	ada.headings(ONE);
	bob.headings(TWO);
	await meet(ada, bob);
	const marks = ada.marks(...ALL);
	expect([marksOf(ONE), marksOf(TWO)]).toContainEqual(marks);
	expect(bob.marks(...ALL)).toEqual(marks);
	expect(new Person(30, bob).marks(...ALL)).toEqual(marks);
});

it('has the headings follow the list that was chosen last', async () => {
	const [ada, bob] = [new Person(20), new Person(10)];
	ada.headings(ONE);
	await meet(ada, bob);
	expect(bob.marks(...ALL)).toEqual(marksOf(ONE));
	bob.headings(TWO);
	await meet(ada, bob);
	for (const each of [ada, bob, new Person(30, ada)])
		expect(each.marks(...ALL)).toEqual(marksOf(TWO));
});

it('leaves the headings that the new list does not name with the list they have', async () => {
	const [first] = headingListLevels(TWO);
	const [ada, bob] = [new Person(10), new Person(20)];
	ada.headings(ONE);
	await meet(ada, bob);
	bob.choose([first!]);
	const marks = [marksOf(TWO)[0], ...marksOf(ONE).slice(1)];
	expect(bob.marks(...ALL)).toEqual(marks);
	await meet(ada, bob);
	for (const each of [ada, bob, new Person(30, ada)]) expect(each.marks(...ALL)).toEqual(marks);
});

it('keeps two headings with two lists as they are when their document is shared', async () => {
	const [one] = headingListLevels(ONE);
	const [two] = headingListLevels(TWO);
	const ada = new Person(10);
	ada.choose([one!], [{ ...two!, paragraphStyleId: 'Heading2' }]);
	const bob = new Person(20, ada);
	await meet(ada, bob);
	for (const each of [ada, bob])
		expect(each.marks('Heading1', 'Heading2', 'Heading3')).toEqual([
			marksOf(ONE)[0],
			marksOf(TWO)[0],
			undefined,
		]);
});

it('takes a heading that no list of the room numbers any more back to what the file has', async () => {
	const [first] = headingListLevels(TWO);
	const file = documentWith();
	const own = createListDefinition(undefined, [{ ...first!, lvlText: 'File %1' }]);
	file.numberingCatalog = own.catalog;
	file.paragraphStyles!.styles.Heading2 = {
		...HEADINGS[1]!,
		numbering: { numId: own.numId, level: 0 },
	};
	const [ada, bob] = [new Person(10, undefined, file), new Person(20, undefined, file)];
	ada.headings(ONE);
	await meet(ada, bob);
	const links = bob.doc.getMap('docx:list-links');
	for (const style of ['Heading2', 'Heading3']) links.delete(style);
	await meet(ada, bob);
	for (const each of [ada, bob])
		expect(each.marks('Heading1', 'Heading2', 'Heading3')).toEqual([
			marksOf(ONE)[0],
			`${first!.numFmt} File %1`,
			undefined,
		]);
});

it('keeps the list of a list style that is applied by somebody else too', async () => {
	const [ada, bob] = [new Person(10), new Person(20)];
	const level = { ...headingListLevels(ONE)[0]!, paragraphStyleId: 'ListNumber' };
	ada.choose([{ ...level, lvlText: 'A' }]);
	await meet(ada, bob);
	bob.choose([{ ...level, lvlText: 'B' }]);
	await meet(ada, bob);
	const { numbering } = ada.model.paragraphStyles!.styles.ListNumber!;
	expect(ada.marks('ListNumber')).toEqual([`${level.numFmt} A`]);
	expect(bob.model.paragraphStyles!.styles.ListNumber!.numbering).toEqual(numbering);
	// The headings have a list of their own.
	bob.headings(TWO);
	await meet(ada, bob);
	expect(ada.marks('Heading1', 'ListNumber')).toEqual([marksOf(TWO)[0], `${level.numFmt} A`]);
});

it('takes nothing else for the name of a list', () => {
	const ada = new Person(10);
	const links = ada.doc.getMap('docx:list-links');
	const before = ada.model;
	ada.doc.transact(() => {
		links.set('Heading1', { numId: 1 });
		links.set('Heading2', 5n);
		links.set('ListNumber', '4503599627370496');
		for (let index = 0; index < 2_000; index++) links.set(`Style${index}`, '__proto__');
	});
	expect(ada.model).toBe(before);
});
