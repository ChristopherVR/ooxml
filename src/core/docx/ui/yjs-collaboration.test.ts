import { afterEach, describe, expect, it } from 'vitest';
import { Schema } from 'prosemirror-model';
import * as Y from 'yjs';
import {
	createCollabSession,
	createMemoryHub,
	createWebSocketTransport,
	transportProvider,
	type CollabSession,
	type WebSocketLike,
} from '../../collab/index';
import { WordYjsCollaboration } from './yjs-collaboration';
import { markSpecs } from './schema-marks';
import { runToInlineNodes, inlineNodeRun } from './run-adapter';
import { hardBreakNodeSpec } from './break-note-schema';
import { imageNodeSpec } from './inline-content-schema';

const schema = new Schema({
	nodes: {
		doc: {
			content: 'paragraph+',
			attrs: { sections: { default: null }, sectionParts: { default: null } },
		},
		paragraph: { content: 'text*' },
		text: {},
	},
});
const sessions: CollabSession[] = [];
const bindings: WordYjsCollaboration[] = [];
afterEach(() => {
	for (const binding of bindings.splice(0)) binding.destroy();
	for (const session of sessions.splice(0)) session.destroy();
});
function pair(autoConnect = true) {
	const hub = createMemoryHub();
	return [0, 1].map((index) => {
		const session = createCollabSession({
			roomId: 'word',
			provider: transportProvider({ transport: hub.createTransport('word') }),
			user: { name: String(index) },
			autoConnect,
			heartbeatMs: 0,
			teardown: false,
		});
		sessions.push(session);
		return session;
	});
}
function bind(
	session: CollabSession,
	initial: ReturnType<Schema['node']>,
	initializeIfEmpty = false,
) {
	const binding = new WordYjsCollaboration(session, initial, {
		documentId: 'package-id',
		initializeIfEmpty,
	});
	bindings.push(binding);
	return binding;
}

describe('Word room bootstrap', () => {
	it('seeds legacy grouped element marks into independent inline anchors', () => {
		const modern = new Schema({
			nodes: {
				doc: { content: 'paragraph+' },
				paragraph: { content: 'inline*' },
				text: { group: 'inline' },
				image: imageNodeSpec,
			},
			marks: markSpecs,
		});
		const image = modern.node(
			'image',
			{ relId: 'rId1', partName: 'word/media/a.png', contentType: 'image/png' },
			undefined,
			[modern.marks.comment!.create({ ids: ['second', 'first'] })],
		);
		const initial = modern.node(
			'doc',
			null,
			modern.node('paragraph', null, [modern.text('L'), image, modern.text('R')]),
		);
		const [a, b] = pair();
		bind(a!, initial, true);
		const joined = bind(b!, initial);
		expect(joined.comments.inlineAnchors.ranges.size).toBe(2);
		expect(inlineNodeRun(joined.state(modern).doc.nodeAt(2)!)?.commentIds).toEqual([
			'first',
			'second',
		]);
	});
	it('requires matching inline anchor projection schemas for v3 rooms', () => {
		const nodes = {
			doc: { content: 'paragraph+' },
			paragraph: { content: 'inline*' },
			text: { group: 'inline' },
			hardBreak: hardBreakNodeSpec,
		};
		const modern = new Schema({ nodes, marks: markSpecs });
		const propertyOnly = new Schema({ nodes });
		const [a, b] = pair();
		const creator = bind(a!, modern.node('doc', null, modern.node('paragraph')), true);
		expect(a!.doc.getMap('docx:identity').get('format')).toBe('word-yjs-v3');
		expect(creator.sharedInlineComments).toBe(true);
		expect(() => bind(b!, propertyOnly.node('doc', null, propertyOnly.node('paragraph')))).toThrow(
			/Unsupported Word collaboration room format/,
		);
		expect(() => creator.state(propertyOnly)).toThrow(/Unsupported Word collaboration schema/);
		expect(bind(b!, modern.node('doc', null, modern.node('paragraph'))).sharedInlineComments).toBe(
			true,
		);
	});
	it('rejects incompatible inline property codecs before exposing a document', () => {
		const modern = new Schema({
			nodes: {
				doc: { content: 'paragraph+' },
				paragraph: { content: 'inline*' },
				text: { group: 'inline' },
				hardBreak: hardBreakNodeSpec,
			},
		});
		const initial = modern.node('doc', null, modern.node('paragraph'));
		const [a, b] = pair();
		const creator = bind(a!, initial, true);
		expect(a!.doc.getMap('docx:identity').get('format')).toBe('word-yjs-v2');
		expect(() => bind(b!, schema.node('doc', null, schema.node('paragraph')))).toThrow(
			/Unsupported Word collaboration room format/,
		);
		expect(() => creator.state(schema)).toThrow(/Unsupported Word collaboration schema/);
		expect(creator.state(modern).doc.toJSON()).toEqual(initial.toJSON());
	});
	it('keeps legacy rooms readable with their matching schema and rejects a v2 writer', () => {
		const [a, b] = pair();
		const initial = schema.node('doc', null, schema.node('paragraph'));
		bind(a!, initial, true);
		expect(a!.doc.getMap('docx:identity').get('format')).toBe('word-yjs-v1');
		const modern = new Schema({
			nodes: {
				doc: { content: 'paragraph+' },
				paragraph: { content: 'inline*' },
				text: { group: 'inline' },
				hardBreak: hardBreakNodeSpec,
			},
		});
		expect(() => bind(b!, modern.node('doc', null, modern.node('paragraph')))).toThrow(
			/Unsupported Word collaboration room format/,
		);
		expect(bind(b!, initial).state(schema).doc.toJSON()).toEqual(initial.toJSON());
	});
	it('retains hard-break run properties and formatting history when another peer joins', () => {
		const inlineSchema = new Schema({
			nodes: {
				doc: { content: 'paragraph+' },
				paragraph: { content: 'inline*' },
				text: { group: 'inline' },
				hardBreak: hardBreakNodeSpec,
			},
			marks: markSpecs,
		});
		const run = {
			text: 'before\nafter',
			bold: true,
			language: 'en-GB',
			formatRevision: {
				kind: 'formatChange' as const,
				author: 'Ada',
				id: '12',
				previousRunPropertiesXml:
					'<w:rPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:i/></w:rPr>',
			},
		};
		const initial = inlineSchema.node('doc', null, [
			inlineSchema.node('paragraph', null, runToInlineNodes(run, inlineSchema)),
		]);
		const [a, b] = pair();
		bind(a!, initial, true);
		const joined = bind(b!, initial).state(inlineSchema).doc;
		expect(joined.toJSON()).toEqual(initial.toJSON());
		expect(inlineNodeRun(joined.child(0).child(1))).toEqual({ ...run, text: '\n' });
	});
	it('preserves sections and header/footer data instead of adopting the joining snapshot', () => {
		const [a, b] = pair();
		const initial = schema.node(
			'doc',
			{ sections: '[{"breakType":"continuous"}]', sectionParts: '[{"header":"retained"}]' },
			[schema.node('paragraph', null, schema.text('creator'))],
		);
		bind(a!, initial, true);
		const other = schema.node('doc', null, [
			schema.node('paragraph', null, schema.text('stale snapshot')),
		]);
		const joined = bind(b!, other).state(schema);
		expect(joined.doc.toJSON()).toEqual(initial.toJSON());
		expect(b!.doc.getMap('docx:identity').get('documentId')).toBe('package-id');
	});
	it('requires actual synchronization before seeding a room', () => {
		const [a] = pair(false);
		const initial = schema.node('doc', null, [schema.node('paragraph')]);
		expect(() => bind(a!, initial, true)).toThrow(/initial provider synchronization/);
		expect(a!.doc.getXmlFragment('docx:body').length).toBe(0);
	});
	it('lets a creator seed an unsynced room only once its write gate opened', () => {
		const [a] = pair(false);
		const initial = schema.node('doc', null, [schema.node('paragraph', null, [schema.text('Hi')])]);
		const options = { documentId: 'package-id', initializeIfEmpty: true, seedWithoutSync: true };
		expect(() => new WordYjsCollaboration(a!, initial, options)).toThrow(
			/initial provider synchronization/,
		);
		a!.gate.open();
		expect(
			() => new WordYjsCollaboration(a!, initial, { ...options, initializeIfEmpty: false }),
		).toThrow(/initial provider synchronization/);
		const binding = new WordYjsCollaboration(a!, initial, options);
		bindings.push(binding);
		expect(a!.synced).toBe(false);
		expect(a!.doc.getXmlFragment('docx:body').length).toBeGreaterThan(0);
	});
	it('refuses seedWithoutSync when the provider confirms sync from a server', () => {
		class StubSocket implements WebSocketLike {
			binaryType = '';
			readyState = 1;
			onopen = null;
			onclose = null;
			onerror = null;
			onmessage = null;
			send() {}
			close() {}
		}
		const session = createCollabSession({
			roomId: 'word',
			provider: transportProvider({
				transport: createWebSocketTransport({
					url: 'wss://collab.example/word',
					WebSocket: StubSocket,
				}),
			}),
			user: { name: 'Ada' },
			autoConnect: false,
			heartbeatMs: 0,
			teardown: false,
		});
		sessions.push(session);
		session.gate.open();
		const initial = schema.node('doc', null, [schema.node('paragraph', null, [schema.text('Hi')])]);
		expect(
			() =>
				new WordYjsCollaboration(session, initial, {
					documentId: 'package-id',
					initializeIfEmpty: true,
					seedWithoutSync: true,
				}),
		).toThrow(/initial provider synchronization/);
		expect(session.doc.getXmlFragment('docx:body').length).toBe(0);
	});
	describe('where something throws', () => {
		const initial = schema.node('doc', null, schema.node('paragraph', null, schema.text('Text')));
		const fail = () => {
			throw new Error('no lists');
		};

		it('leaves the room empty, so that the creator can start it again', () => {
			const [a, b] = pair() as [CollabSession, CollabSession];
			const options = {
				documentId: 'package-id',
				initializeIfEmpty: true,
				initialComments: [{ id: 'c', author: 'Ada', text: 'x', resolved: true }],
				initialMedia: new Map([
					['word/media/a.png', { contentType: 'image/png', bytes: new Uint8Array([1]) }],
				]),
			};
			const nothing = Y.encodeStateAsUpdate(a.doc);
			const start = () =>
				new WordYjsCollaboration(a, initial, options, ({ doc }) => {
					doc.getMap('docx:lists').set('first', true);
					fail();
				});
			expect(start).toThrow('no lists');
			expect(Y.encodeStateAsUpdate(a.doc)).toEqual(nothing);
			const names = ['identity', 'attributes', 'comments', 'comments:resolved', 'media', 'assets'];
			for (const { doc } of [a, b]) {
				expect(doc.getXmlFragment('docx:body')).toHaveLength(0);
				for (const name of [...names, 'lists']) expect(doc.getMap(`docx:${name}`).size).toBe(0);
			}
			expect(() => bind(b, initial)).toThrow('has not been initialized');
			expect(bind(a, initial, true).created).toBe(true);
			const joined = bind(b, initial);
			expect(joined.created).toBe(false);
			expect(joined.state(schema).doc.textContent).toBe('Text');
		});

		it('leaves no callback on the document of the host, as after its end', () => {
			const [a] = pair() as [CollabSession, CollabSession];
			const callbacks = () =>
				[...a.doc.share.values()].reduce((sum, type) => sum + type._eH.l.length, 0);
			const before = callbacks();
			const options = { documentId: 'package-id', initializeIfEmpty: true };
			expect(() => new WordYjsCollaboration(a, initial, options, fail)).toThrow('no lists');
			expect(callbacks()).toBe(before);
			const binding = bind(a, initial, true);
			expect(callbacks()).toBeGreaterThan(before);
			binding.destroy();
			expect(callbacks()).toBe(before);
		});

		it.each([true, false])('or not, a host keeps what it wrote at once (it does: %s)', (throws) => {
			const [a, b] = pair() as [CollabSession, CollabSession];
			const { clientID } = a.doc;
			const options = { documentId: 'package-id', initializeIfEmpty: true };
			a.doc.transact(() => {
				a.doc.getMap('host').set('before', 1);
				const start = () =>
					new WordYjsCollaboration(a, initial, options, () => {
						if (throws) fail();
					});
				if (throws) expect(start).toThrow('no lists');
				else bindings.push(start());
				a.doc.getMap('host').set('after', 2);
			});
			expect(a.doc.clientID).toBe(clientID);
			expect(b.doc.getMap('host').toJSON()).toEqual({ before: 1, after: 2 });
			expect(b.doc.getXmlFragment('docx:body')).toHaveLength(throws ? 0 : 1);
		});
	});

	// The server of the second one did not answer in time, so the room looks empty to it.
	describe.each([
		[1, 2],
		[2, 1],
	])('in a room of client %i that client %i takes for empty', (first, late) => {
		const saying = (text: string, sections: string | null = null) =>
			schema.node('doc', { sections }, schema.node('paragraph', null, schema.text(text)));
		const LAYOUT = '[{"breakType":"continuous"}]';
		const join = (
			hub: ReturnType<typeof createMemoryHub>,
			clientID: number,
			autoConnect = true,
		) => {
			const doc = new Y.Doc();
			doc.clientID = clientID;
			const session = createCollabSession({
				roomId: 'word',
				doc,
				provider: transportProvider({ transport: hub.createTransport('word') }),
				user: { name: String(clientID) },
				autoConnect,
				heartbeatMs: 0,
				teardown: false,
			});
			sessions.push(session);
			return session;
		};
		/** With a server in it: who is alone on a hub is never synchronized. */
		const servedHub = () => {
			const hub = createMemoryHub();
			join(hub, 99);
			return hub;
		};
		const create = (session: CollabSession, text: string, alongside?: () => void) => {
			session.gate.open();
			const options = { documentId: 'package-id', initializeIfEmpty: true, seedWithoutSync: true };
			bindings.push(new WordYjsCollaboration(session, saying(text), options, alongside));
		};

		it('destroys nothing when its start fails', () => {
			const hub = servedHub();
			const there = join(hub, first);
			bind(there, saying('First', LAYOUT), true);
			const other = join(hub, late, false);
			expect(() =>
				create(other, 'Late', () => {
					throw new Error('no lists');
				}),
			).toThrow('no lists');
			other.connect();
			for (const session of [there, other, join(hub, 9)]) {
				const joined = bind(session, saying('Other'));
				expect(joined.created).toBe(false);
				expect(joined.state(schema).doc.textContent).toBe('First');
				expect(joined.state(schema).doc.attrs.sections).toBe(LAYOUT);
			}
		});

		it('leaves a room that can be joined, with the text of both, when it starts', () => {
			const hub = servedHub();
			const there = join(hub, first);
			bind(there, saying('First'), true);
			const other = join(hub, late, false);
			create(other, 'Late');
			other.connect();
			const { textContent } = bind(join(hub, 9), saying('Other')).state(schema).doc;
			expect([textContent.includes('First'), textContent.includes('Late')]).toEqual([true, true]);
		});
	});

	it('creates a shared empty text container without adding initial content to local undo', () => {
		const [a, b] = pair();
		const initial = schema.node('doc', null, [schema.node('paragraph')]);
		const binding = bind(a!, initial, true);
		bind(b!, initial);
		expect(binding.fragment.get(0).toString()).toBe('<paragraph></paragraph>');
		expect(binding.canUndo()).toBe(false);
		binding.destroy();
		binding.destroy();
		expect(() => binding.state(schema)).toThrow(/destroyed/);
		expect(a!.status).toBe('connected');
	});
});
