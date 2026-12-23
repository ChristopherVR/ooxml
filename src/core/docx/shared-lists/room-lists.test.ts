import { afterEach, expect, it, vi } from 'vitest';
import {
	createCollabSession,
	createMemoryHub,
	transportProvider,
	type CollabSession,
} from '../../collab/index';
import { createDocument, ensureListDefinition } from '../index';
import { MAX_ROOM_LISTS, WordYjsLists } from './room-lists';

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
		const fragment = session.doc.getXmlFragment('docx:body');
		return new WordYjsLists({ session, fragment, stories: [] }, source);
	}) as [WordYjsLists, WordYjsLists];
}
const listed = () => {
	const first = ensureListDefinition(undefined, 'bullet');
	const second = ensureListDefinition(first.catalog, 'multilevel');
	return {
		source: first.catalog,
		model: { ...createDocument(), numberingCatalog: second.catalog },
	};
};

it('gives the lists the file does not have, once', () => {
	const [a, b] = pair();
	const seen = vi.fn();
	const stop = b.observe(seen);
	const { model } = listed();
	a.publish(model);
	a.publish(model);
	expect(seen).toHaveBeenCalledOnce();
	const installed = b.install(createDocument());
	expect(Object.keys(installed.numberingCatalog!.nums)).toEqual(['2']);
	expect(b.install(installed)).toBe(installed);
	stop();
});

it('says when a list finds no room, and gives the others what it can', () => {
	const [a, b] = pair();
	const { model } = listed();
	expect(a.publish(model)).toBe(true);
	const map = sessions[0]!.doc.getMap('docx:lists');
	sessions[0]!.doc.transact(() => {
		for (let index = 1; index < MAX_ROOM_LISTS; index++) map.set(`x${index}`, '');
	});
	const third = ensureListDefinition(model.numberingCatalog, 'bullet');
	const more = { ...model, numberingCatalog: third.catalog };
	expect(a.publish(more)).toBe(false);
	expect(map.size).toBe(MAX_ROOM_LISTS);
	expect(Object.keys(b.install(createDocument()).numberingCatalog!.nums)).toEqual(['2']);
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

it('refuses what is no list once, however often the lists are installed', () => {
	const [, b] = pair();
	const map = sessions[1]!.doc.getMap('docx:lists');
	map.set('3.1', '{"levels":[]}');
	const parse = vi.spyOn(JSON, 'parse');
	try {
		const model = createDocument();
		for (let round = 0; round < 5; round++) expect(b.install(model)).toBe(model);
		expect(parse).toHaveBeenCalledOnce();
	} finally {
		parse.mockRestore();
	}
});

it('takes nothing from a viewer', () => {
	const [a, b] = pair(true);
	a.publish(listed().model);
	const model = createDocument();
	expect(b.install(model)).toBe(model);
});
