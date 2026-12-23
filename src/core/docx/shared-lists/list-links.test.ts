// Everybody in a room has the same list for the headings and for each list style, whatever came
// first.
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
import type { ListSource } from './definition';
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
		const fragment = this.doc.getXmlFragment('docx:body');
		const source: ListSource | undefined = file && {
			numberingCatalog: file.numberingCatalog,
			paragraphStyles: file.paragraphStyles,
		};
		this.lists = new WordYjsLists({ session, fragment, stories: [] }, source);
		this.model = this.lists.install(file ?? documentWith());
		this.lists.observe(() => (this.model = this.lists.install(this.model)));
	}

	/** Makes a list whose levels number the styles they name. */
	choose(levels: readonly NumberingLevelDefinition[]): void {
		const { catalog, numId } = createListDefinition(this.model.numberingCatalog, levels);
		const styles = linkStylesToList(this.model.paragraphStyles, levels, numId)!;
		this.model = { ...this.model, numberingCatalog: catalog, paragraphStyles: styles };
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

it('takes a heading that the new list does not name back to what the file has', async () => {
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
	bob.choose([first!]);
	await meet(ada, bob);
	for (const each of [ada, bob])
		expect(each.marks('Heading1', 'Heading2', 'Heading3')).toEqual([
			marksOf(TWO)[0],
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

it('follows the list to its new number', async () => {
	const [ada, bob] = [new Person(20), new Person(10)];
	// Both lists are number 1: these catalogs do not say that they are shared.
	ada.headings(ONE);
	bob.choose([{ level: 0, start: 1, numFmt: 'bullet', lvlText: 'B' }]);
	await meet(ada, bob);
	for (const each of [ada, bob]) {
		expect(each.marks(...ALL)).toEqual(marksOf(ONE));
		expect(each.model.paragraphStyles!.styles.Heading1!.numbering!.numId).not.toBe(1);
	}
});

it('takes nothing else for the name of a list', () => {
	const ada = new Person(10);
	const links = ada.doc.getMap('docx:list-links');
	const before = ada.model;
	ada.doc.transact(() => {
		links.set('headings', { numId: 1 });
		links.set('style:ListNumber', '5.1');
		for (let index = 0; index < 2_000; index++) links.set(`style:${index}`, '__proto__');
	});
	expect(ada.model).toBe(before);
});
