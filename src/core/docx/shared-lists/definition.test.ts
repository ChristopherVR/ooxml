import { describe, expect, it, vi } from 'vitest';
import { randomIdSource } from '../../opc/reproducible';
import { createDocument, ensureListDefinition, resolveNumberingLevel } from '../index';
import type { DocumentModel } from '../model';
import type { ParagraphStyleCatalog, ParagraphStyleDefinition } from '../model-paragraph';
import {
	MAX_SHARED_LIST_TEXT,
	readSharedList,
	sharedListText,
	sharedNumbering,
	withFileLists,
	withListDefinitions,
} from './definition';

/** `model` with the one list that `text` gives, as a room installs it. */
function withSharedList(model: DocumentModel, numId: string, text: unknown): DocumentModel {
	const definition = readSharedList(text);
	if (!definition) return model;
	const lists = [[numId, definition.levels] as const];
	return { ...model, numberingCatalog: withListDefinitions(model.numberingCatalog, lists) };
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
		const other = withSharedList(
			createDocument(),
			numId,
			sharedListText(model.numberingCatalog, numId),
		);
		for (let index = 0; index < 9; index++)
			expect(resolveNumberingLevel(other.numberingCatalog!, numId, index)).toEqual(
				resolveNumberingLevel(model.numberingCatalog!, numId, index),
			);
	});

	it.each([40_000, 2_147_483_647, -5])('keeps a level that starts at %i', (start) => {
		const { model, numId } = withList('multilevel');
		const [num] = Object.values(model.numberingCatalog!.abstractNums);
		num!.levels[0] = { ...num!.levels[0]!, start };
		const other = withSharedList(
			createDocument(),
			numId,
			sharedListText(model.numberingCatalog, numId),
		);
		expect(resolveNumberingLevel(other.numberingCatalog!, numId, 0)!.start).toBe(start);
	});

	it('goes in place of what has its number, and takes no definition others use', () => {
		const own = withList('bullet');
		const { model, numId } = withList('multilevel');
		expect(own.numId).toBe(numId);
		const other = withSharedList(own.model, numId, sharedListText(model.numberingCatalog, numId));
		expect(resolveNumberingLevel(other.numberingCatalog!, numId, 0)!.lvlText).toBe('%1.');
		expect(Object.keys(other.numberingCatalog!.abstractNums)).toHaveLength(1);
		const [abstractNumId] = Object.keys(own.model.numberingCatalog!.abstractNums);
		own.model.numberingCatalog!.nums['9'] = { id: '9', abstractNumId: abstractNumId! };
		const both = withSharedList(own.model, numId, sharedListText(model.numberingCatalog, numId));
		expect(resolveNumberingLevel(both.numberingCatalog!, '9', 0)!.lvlText).toBe('•');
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
});

describe('new lists of a shared document', () => {
	it('get ids that nobody else draws and no file has', () => {
		let catalog = sharedNumbering(undefined);
		const ids = Array.from({ length: 20 }, () => {
			const created = ensureListDefinition(catalog, 'bullet');
			({ catalog } = created);
			return created.numId;
		});
		expect(new Set(ids).size).toBe(20);
		// In the upper half of what a signed 32-bit integer holds.
		expect(ids.every((id) => id >= 2 ** 30 && id <= 2 ** 31 - 1)).toBe(true);
	});

	it('are drawn again when the room or the file has the id', () => {
		const drawn = [5, 5, 6, 7, 7, 8];
		const draw = vi.spyOn(randomIdSource, 'next').mockImplementation(() => drawn.shift()!);
		try {
			const first = 2 ** 30;
			const numbering = { numId: first + 6, level: 0 };
			const styles = { A: { id: 'A', name: 'A', formatting: {}, numbering } };
			// The file has a style in a list that it does not define.
			const file = { paragraphStyles: { docDefaults: {}, styles, warnings: [] } };
			const { catalog, numId } = ensureListDefinition(sharedNumbering(undefined, file), 'bullet');
			const second = ensureListDefinition(catalog, 'bullet');
			const third = ensureListDefinition(second.catalog, 'bullet');
			expect([numId, second.numId, third.numId]).toEqual([first + 5, first + 7, first + 8]);
		} finally {
			draw.mockRestore();
		}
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
