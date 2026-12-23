import { afterEach, expect, it, vi } from 'vitest';
import {
	createCollabSession,
	createMemoryHub,
	transportProvider,
	type CollabSession,
} from '../../collab/index';
import { createDocument, ensureListDefinition } from '../index';
import { WordYjsLists } from './yjs-lists';

const sessions: CollabSession[] = [];
afterEach(() => {
	for (const session of sessions.splice(0)) session.destroy();
});
function pair(viewer = false) {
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
		return new WordYjsLists(session);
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
	const { source, model } = listed();
	a.publish(model, source);
	a.publish(model, source);
	expect(seen).toHaveBeenCalledOnce();
	const installed = b.install(createDocument());
	expect(Object.keys(installed.numberingCatalog!.nums)).toEqual(['2']);
	expect(b.install(installed)).toBe(installed);
	stop();
});

it('takes nothing from a viewer', () => {
	const [a, b] = pair(true);
	a.publish(listed().model, undefined);
	const model = createDocument();
	expect(b.install(model)).toBe(model);
});
