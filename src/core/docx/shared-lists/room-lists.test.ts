import { afterEach, describe, expect, it, vi } from 'vitest';
import * as Y from 'yjs';
import {
	createCollabSession,
	createMemoryHub,
	transportProvider,
	type CollabSession,
} from '../../collab/index';
import { createDocument, ensureListDefinition, resolveNumberingLevel } from '../index';
import type { DocumentModel } from '../model';
import { sharedNumbering } from './definition';
import { withSavedNumbers } from './numbers';
import { MAX_ROOM_LISTS, WordYjsLists } from './room-lists';

/** The first id of a list of a room. */
const FIRST = String(2 ** 30);
const sessions: CollabSession[] = [];
afterEach(() => {
	for (const session of sessions.splice(0)) session.destroy();
});
/** Two people with the file whose one list is `listed().source`. */
function pair(viewer = false) {
	const source = { numberingCatalog: listed().source };
	const hub = createMemoryHub();
	return ['Ada', 'Bob'].map((name) => {
		const session = createCollabSession({
			roomId: 'lists',
			provider: transportProvider({ transport: hub.createTransport('lists') }),
			user: { name, ...(viewer && name === 'Ada' ? { role: 'viewer' as const } : {}) },
			heartbeatMs: 0,
			teardown: false,
		});
		sessions.push(session);
		return new WordYjsLists(session, source);
	}) as [WordYjsLists, WordYjsLists];
}
/** A file with one list, and a model of it in a room where somebody made another. */
const listed = () => {
	const first = ensureListDefinition(undefined, 'bullet');
	const second = ensureListDefinition(sharedNumbering(first.catalog), 'multilevel');
	return {
		source: first.catalog,
		id: String(second.numId),
		model: { ...createDocument(), numberingCatalog: second.catalog },
	};
};
const numsOf = (model: DocumentModel) => Object.keys(model.numberingCatalog?.nums ?? {});

it('gives the lists the file does not have, once', () => {
	const [a, b] = pair();
	const seen = vi.fn();
	const stop = b.observe(seen);
	const { model, id } = listed();
	a.publish(model);
	a.publish(model);
	expect(seen).toHaveBeenCalledOnce();
	const installed = b.install(createDocument());
	expect(numsOf(installed)).toEqual([id]);
	expect(b.install(installed)).toBe(installed);
	stop();
});

it('says when a list finds no room, and gives the others what it can', () => {
	const [a, b] = pair();
	const { model, id } = listed();
	expect(a.publish(model)).toBe(true);
	const map = sessions[1]!.doc.getMap('docx:lists');
	const fill = (count: number, entry: (index: number) => string) =>
		sessions[1]!.doc.transact(() => {
			for (let index = 0; index < count; index++) map.set(entry(index), true);
		});
	// What is no list takes no room.
	fill(MAX_ROOM_LISTS, (index) => `x${index}`);
	const third = ensureListDefinition(model.numberingCatalog, 'bullet');
	expect(a.publish({ ...model, numberingCatalog: third.catalog })).toBe(true);
	const text = '{"levels":[{"level":0,"start":1,"numFmt":"decimal","lvlText":"%1."}]}';
	fill(MAX_ROOM_LISTS - 2, (index) => `${2 ** 30 + index}.${text}`);
	const fourth = ensureListDefinition(third.catalog, 'bullet');
	expect(a.publish({ ...model, numberingCatalog: fourth.catalog })).toBe(false);
	const nums = numsOf(b.install(createDocument()));
	expect(nums).toHaveLength(MAX_ROOM_LISTS);
	expect(nums).toEqual(expect.arrayContaining([id, String(third.numId)]));
	expect(nums).not.toContain(String(fourth.numId));
});

it('says when a list is too large, and looks at it once', () => {
	const [a] = pair();
	const { model } = listed();
	const levels = Object.values(model.numberingCatalog.abstractNums).at(-1)!.levels;
	levels[0] = { ...levels[0]!, lvlText: 'x'.repeat(40_000) };
	const write = vi.spyOn(JSON, 'stringify');
	try {
		expect(a.publish(model)).toBe(false);
		const { length } = write.mock.calls;
		expect(a.publish(model)).toBe(false);
		expect(write.mock.calls).toHaveLength(length);
	} finally {
		write.mockRestore();
	}
});

it('has the list as it was made when it came with the text that starts the room', () => {
	const [doc, copy] = [new Y.Doc(), new Y.Doc()];
	const file = { numberingCatalog: listed().source };
	const lists = new WordYjsLists({ doc, canWrite: () => true }, file);
	const { model, id } = listed();
	expect(new WordYjsLists({ doc: copy, canWrite: () => true }, file).publish(model)).toBe(true);
	const entries = doc.getMap('docx:lists');
	doc.transact(() => {
		Y.applyUpdate(doc, Y.encodeStateAsUpdate(copy));
		const write = vi.spyOn(entries, 'set');
		expect(lists.publish(model)).toBe(true);
		expect(write).not.toHaveBeenCalled();
		write.mockRestore();
	});
	expect(entries.size).toBe(1);
	expect(numsOf(model)).toContain(id);
	// Nothing in the place of what this editor made, such as a picture bullet.
	expect(lists.install(model)).toBe(model);
});

it('takes a list that the opened file names without a definition, as version 3.0.0 saves it', () => {
	const { model, id } = listed();
	const item = { type: 'paragraph' as const, id: 'p', runs: [] };
	const file = {
		...createDocument(),
		blocks: [{ ...item, numbering: { numId: Number(id), level: 0 } }],
	};
	const doc = new Y.Doc();
	const session = { doc, canWrite: () => true };
	new WordYjsLists(session, { numberingCatalog: listed().source }).publish(model);
	const lists = new WordYjsLists(session, file);
	const installed = lists.install(file);
	expect(numsOf(installed)).toEqual([id]);
	expect(lists.missing(installed).size).toBe(0);
	const saved = withSavedNumbers(installed, file);
	expect(numsOf(saved)).toEqual(['1']);
	expect(saved.blocks[0]).toMatchObject({ numbering: { numId: 1 } });
});

it('names the lists that text is in and that nobody defined', () => {
	const [a] = pair();
	const { model, id } = listed();
	const item = (numId: number | string) => ({
		type: 'paragraph' as const,
		id: `p${numId}`,
		runs: [],
		numbering: { numId: Number(numId), level: 0 },
	});
	const other = Number(id) + (id === String(2 ** 31 - 1) ? -1 : 1);
	const text = { ...model, blocks: [item(0), item(1), item(id), item(7), item(7)] };
	expect([...a.missing(text)]).toEqual(['7']);
	const note = { ...text, footnotes: [{ id: '1', blocks: [item(other)] }] };
	expect([...a.missing(note)].sort()).toEqual([String(other), '7'].sort());
	// The same blocks in a document that has the list.
	const nums = { ...model.numberingCatalog.nums, 7: { id: '7', abstractNumId: '0' } };
	const defined = { ...text, numberingCatalog: { ...model.numberingCatalog, nums } };
	expect(a.missing(defined).size).toBe(0);
	// What the file itself names was never made by anybody here.
	const lists = new WordYjsLists({ doc: new Y.Doc(), canWrite: () => true }, text);
	expect(lists.missing(text).size).toBe(0);
});

it('gives no list whose number a file could have', () => {
	const [a, b] = pair();
	const own = ensureListDefinition(listed().source, 'multilevel');
	expect(a.publish({ ...createDocument(), numberingCatalog: own.catalog })).toBe(false);
	const model = createDocument();
	expect(b.install(model)).toBe(model);
});

it('takes nothing from a viewer', () => {
	const [a, b] = pair(true);
	a.publish(listed().model);
	const model = createDocument();
	expect(b.install(model)).toBe(model);
});

describe('an entry that is known', () => {
	/** Somebody in the room, and the entry of a list made there. */
	function room() {
		const [ada, bob] = [new Y.Doc(), new Y.Doc()];
		ada.on('update', (update: Uint8Array) => Y.applyUpdate(bob, update));
		bob.on('update', (update: Uint8Array) => Y.applyUpdate(ada, update));
		const join = (doc: Y.Doc) => {
			const session = { doc, canWrite: () => true } as unknown as CollabSession;
			return new WordYjsLists(session);
		};
		const { model, id } = listed();
		const lists = join(ada);
		const { catalog, numId } = ensureListDefinition(sharedNumbering(undefined), 'decimal');
		lists.publish({ ...model, numberingCatalog: catalog });
		const entries = bob.getMap<unknown>('docx:lists');
		const [key] = [...entries.keys()] as [string];
		return { ada, bob, join, lists, entries, key, id: String(numId), other: id };
	}
	const markOf = (lists: WordYjsLists, id: string) => {
		const { numberingCatalog } = lists.install(createDocument());
		return numberingCatalog && resolveNumberingLevel(numberingCatalog, id, 0)?.lvlText;
	};

	it.each([
		['another text', '{"levels":[{"level":0,"start":1,"numFmt":"decimal","lvlText":"%1!"}]}'],
		['a value JSON does not know', 5n],
	])('stays as it was when its value becomes %s, also for who joins', (_name, value) => {
		const { bob, join, lists, entries, key, id } = room();
		const told = vi.fn();
		lists.observe(told);
		entries.set(key, value);
		expect(markOf(lists, id)).toBe('%1.');
		expect(told).not.toHaveBeenCalled();
		expect(markOf(join(bob), id)).toBe('%1.');
	});

	it('is not taken when it is gone again at once', () => {
		const { bob, lists, entries, key, id } = room();
		const other = String(id === FIRST ? 2 ** 30 + 1 : FIRST);
		bob.transact(() => {
			entries.set(`${other}${key.slice(key.indexOf('.'))}`, true);
			entries.delete(`${other}${key.slice(key.indexOf('.'))}`);
		});
		expect(markOf(lists, other)).toBeUndefined();
	});

	it('stays when it is deleted, and whoever joins then has none', () => {
		const { bob, join, lists, entries, key, id } = room();
		entries.delete(key);
		expect(markOf(lists, id)).toBe('%1.');
		expect(markOf(join(bob), id)).toBeUndefined();
	});

	it('is one of two definitions of an id by the same rule for all, in any order', () => {
		const { bob, join, lists, entries, id } = room();
		// What an editor that draws the same id would give.
		const second = ensureListDefinition(undefined, 'bullet').catalog;
		second.nums = { [id]: { id, abstractNumId: Object.keys(second.abstractNums)[0]! } };
		const apart = new Y.Doc();
		join(apart).publish({ ...createDocument(), numberingCatalog: second });
		const early = join(bob);
		Y.applyUpdate(bob, Y.encodeStateAsUpdate(apart));
		expect(entries.size).toBe(2);
		const marks = [lists, early, join(bob)].map((each) => markOf(each, id));
		expect(marks[0]).toMatch(/^(?:%1\.|•)$/);
		expect(new Set(marks).size).toBe(1);
	});
});

it('refuses what is no list once, however often the lists are installed', () => {
	const [, b] = pair();
	const map = sessions[1]!.doc.getMap('docx:lists');
	map.set(`${listed().id}.{"levels":[]}`, true);
	const parse = vi.spyOn(JSON, 'parse');
	try {
		const model = createDocument();
		for (let round = 0; round < 5; round++) expect(b.install(model)).toBe(model);
		expect(parse).not.toHaveBeenCalled();
	} finally {
		parse.mockRestore();
	}
});
