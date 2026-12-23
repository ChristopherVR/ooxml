import { describe, expect, it } from 'vitest';
import { createDocument, ensureListDefinition, resolveNumberingLevel } from '../index';
import type { DocumentModel } from '../model';
import type { ParagraphStyleCatalog, ParagraphStyleDefinition } from '../model-paragraph';
import {
	MAX_SHARED_LIST_TEXT,
	readSharedList,
	sharedListText,
	sharedNumbering,
	withFileLists,
	withSharedLists,
	isSharedListId,
} from './definition';

/** `model` with the one list that `text` gives, as a room installs it. */
function withSharedList(model: DocumentModel, numId: string, text: unknown): DocumentModel {
	const definition = isSharedListId(numId) ? readSharedList(text) : undefined;
	return withSharedLists(model, definition ? [[numId, definition]] : []);
}

function withList(kind: 'bullet' | 'multilevel') {
	const { catalog, numId } = ensureListDefinition(undefined, kind);
	const model: DocumentModel = { ...createDocument(), numberingCatalog: catalog };
	return { model, numId: String(numId) };
}
const level = (fields: object = {}) => ({
	level: 0,
	start: 1,
	numFmt: 'decimal',
	lvlText: '%1.',
	...fields,
});
const textOf = (...levels: object[]) => JSON.stringify({ levels });

describe('a list sent to another editor', () => {
	it('arrives with every level, under the same number', () => {
		const { model, numId } = withList('multilevel');
		const other = withSharedList(createDocument(), numId, sharedListText(model, numId));
		for (let index = 0; index < 9; index++)
			expect(resolveNumberingLevel(other.numberingCatalog!, numId, index)).toEqual(
				resolveNumberingLevel(model.numberingCatalog!, numId, index),
			);
	});

	it.each([40_000, 2_147_483_647, -5])('keeps a level that starts at %i', (start) => {
		const { model, numId } = withList('multilevel');
		const [num] = Object.values(model.numberingCatalog!.abstractNums);
		num!.levels[0] = { ...num!.levels[0]!, start };
		const other = withSharedList(createDocument(), numId, sharedListText(model, numId));
		expect(resolveNumberingLevel(other.numberingCatalog!, numId, 0)!.start).toBe(start);
	});

	it('goes in place of what has its number, and takes no definition others use', () => {
		const own = withList('bullet');
		const { model, numId } = withList('multilevel');
		expect(own.numId).toBe(numId);
		const other = withSharedList(own.model, numId, sharedListText(model, numId));
		expect(resolveNumberingLevel(other.numberingCatalog!, numId, 0)!.lvlText).toBe('%1.');
		expect(Object.keys(other.numberingCatalog!.abstractNums)).toHaveLength(1);
		const [abstractNumId] = Object.keys(own.model.numberingCatalog!.abstractNums);
		own.model.numberingCatalog!.nums['9'] = { id: '9', abstractNumId: abstractNumId! };
		const both = withSharedList(own.model, numId, sharedListText(model, numId));
		expect(resolveNumberingLevel(both.numberingCatalog!, '9', 0)!.lvlText).toBe('•');
	});

	it('numbers the styles it is linked to', () => {
		const { model, numId } = withList('multilevel');
		const styles = {
			styles: { H1: { id: 'H1', name: 'H1' } },
			warnings: [],
		} as unknown as NonNullable<DocumentModel['paragraphStyles']>;
		const text = JSON.stringify({ levels: [level({ paragraphStyleId: 'H1' })], linked: true });
		const other = withSharedList({ ...createDocument(), paragraphStyles: styles }, '7', text);
		expect(other.paragraphStyles!.styles.H1!.numbering).toEqual({ numId: 7, level: 0 });
		// Not linked where it was made: the text does not say that it is.
		expect(readSharedList(sharedListText(model, numId))!.linked).toBeUndefined();
	});
});

describe('a definition from another editor', () => {
	it('keeps the known fields and leaves out what does not fit', () => {
		const read = readSharedList(
			textOf(
				level({
					hangingTwips: -5,
					indentLeftTwips: 720,
					suffix: 'tabs',
					pictureBulletId: '1',
					markerFormat: { color: 'red', bold: true, textScene3d: {} },
					extra: { deep: true },
				}),
				level({ level: 1, lvlText: 'a\u0000b' }),
				level({ level: 12 }),
			),
		);
		expect(read).toEqual({
			levels: [{ ...level(), indentLeftTwips: 720, markerFormat: { bold: true } }],
		});
	});

	it.each([
		['no text', 5],
		['no JSON', '{'],
		['no list', '[]'],
		['no levels', textOf()],
		['too long', textOf(level()) + ' '.repeat(MAX_SHARED_LIST_TEXT)],
		['two levels with one number', textOf(level(), level())],
	])('is left out when it is %s', (_name, text) => {
		const model = createDocument();
		expect(withSharedList(model, '3', text)).toBe(model);
	});

	it.each(['0', '-1', '01', '1.5', '__proto__', '2147483648'])(
		'is left out under the number %s',
		(id) => {
			const model = createDocument();
			expect(withSharedList(model, id, textOf(level()))).toBe(model);
		},
	);
});

describe('new lists of a shared document', () => {
	it('do not take the next free number', () => {
		let catalog = sharedNumbering(undefined);
		const ids = Array.from({ length: 20 }, () => {
			const created = ensureListDefinition(catalog, 'bullet');
			({ catalog } = created);
			return created.numId;
		});
		expect(new Set(ids).size).toBe(20);
		expect(ids.every((id) => id >= 1 && id <= 32_767)).toBe(true);
		expect(ids).not.toEqual(Array.from({ length: 20 }, (_, index) => index + 1));
	});
});

it('leaves the lists that are not in the file, and what they number, on joining', () => {
	const { model, numId } = withList('bullet');
	const inFile = { numId: Number(numId), level: 0 };
	const heading = { id: 'Heading1', name: 'heading 1', formatting: {} };
	const mine = { id: 'Mine', name: 'Mine', formatting: {} };
	const styles = (...list: ParagraphStyleDefinition[]): ParagraphStyleCatalog => ({
		docDefaults: {},
		styles: Object.fromEntries(list.map((style) => [style.id, style])),
		warnings: [],
	});
	const file = {
		numberingCatalog: model.numberingCatalog,
		paragraphStyles: styles({ ...heading, numbering: inFile }),
	};
	const own = ensureListDefinition(model.numberingCatalog, 'multilevel');
	const numbering = { numId: own.numId, level: 0 };
	const joiner: DocumentModel = {
		...model,
		numberingCatalog: own.catalog,
		paragraphStyles: styles({ ...heading, numbering }, { ...mine, numbering }),
	};
	const joined = withFileLists(joiner, file);
	expect(joined.numberingCatalog).toBe(model.numberingCatalog);
	expect(joined.paragraphStyles).toEqual(styles({ ...heading, numbering: inFile }, mine));
	const blank = withFileLists(joiner, undefined);
	expect(blank).not.toHaveProperty('numberingCatalog');
	expect(blank.paragraphStyles).toEqual(styles(heading, mine));
});
