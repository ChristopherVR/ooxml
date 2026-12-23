import { afterEach, describe, expect, it } from 'vitest';
import { Schema } from 'prosemirror-model';
import {
	createCollabSession,
	createMemoryHub,
	transportProvider,
	type CollabSession,
} from '../../collab/index';
import { WordYjsCollaboration } from './yjs-collaboration';

const schema = new Schema({
	nodes: { doc: { content: 'paragraph+' }, paragraph: { content: 'text*' }, text: {} },
});
const initial = schema.node('doc', null, [schema.node('paragraph', null, schema.text('Text'))]);
const sessions: CollabSession[] = [];
const bindings: WordYjsCollaboration[] = [];
afterEach(() => {
	for (const binding of bindings.splice(0)) binding.destroy();
	for (const session of sessions.splice(0)) session.destroy();
});
function pair() {
	let deliver = true;
	const hub = createMemoryHub({ filter: () => deliver });
	const peers = ['Ada', 'Grace'].map((name) => {
		const session = createCollabSession({
			roomId: 'word-comments',
			user: { name },
			provider: transportProvider({ transport: hub.createTransport('word-comments') }),
			heartbeatMs: 0,
			teardown: false,
		});
		sessions.push(session);
		return session;
	});
	const word = peers.map((session, index) => {
		const binding = new WordYjsCollaboration(session, initial, {
			documentId: 'source',
			initializeIfEmpty: index === 0,
			initialComments: [{ id: 'root', author: 'Ada', text: 'Review' }],
		});
		bindings.push(binding);
		return binding;
	});
	return {
		a: word[0]!,
		b: word[1]!,
		partition: () => {
			deliver = false;
		},
		sync: () => {
			deliver = true;
			peers[0]!.resync();
		},
	};
}
describe('DOM-free Word Yjs thread records', () => {
	it('retains source review settings missing from an older room attribute map', () => {
		const { b } = pair();
		const settingsSchema = new Schema({
			nodes: {
				doc: { content: 'paragraph+', attrs: { trackChanges: { default: false } } },
				paragraph: { content: 'text*' },
				text: {},
			},
		});
		const source = settingsSchema.node('doc', { trackChanges: true }, [
			settingsSchema.node('paragraph', null, settingsSchema.text('Text')),
		]);
		const joined = new WordYjsCollaboration(b.session, source, { documentId: 'source' });
		bindings.push(joined);
		expect(joined.state(settingsSchema).doc.attrs.trackChanges).toBe(true);
		expect(b.session.doc.getMap('docx:attributes').has('trackChanges')).toBe(false);
	});
	it('merges independent replies and resolution without replacing the thread snapshot', () => {
		const { a, b, partition, sync } = pair();
		partition();
		a.comments.reply('root', 'Ada', 'A reply', () => 'a');
		b.comments.reply('root', 'Grace', 'B reply', () => 'b');
		b.comments.resolve('root', true);
		sync();
		expect(a.comments.all()).toEqual(b.comments.all());
		expect(a.comments.all()).toHaveLength(3);
		a.undo();
		expect(b.comments.all()).toEqual([
			{ id: 'b', parentId: 'root', author: 'Grace', text: 'B reply' },
			{ id: 'root', author: 'Ada', text: 'Review', resolved: true },
		]);
		const snapshot = a.comments.all();
		snapshot[0]!.text = 'External mutation';
		expect(a.comments.all()[0]!.text).toBe('B reply');
	});
	it('gives a co-author the formatting of a reply', () => {
		const { a, b } = pair();
		const runs = [{ text: 'A ' }, { text: 'reply', bold: true, link: 'https://example.com' }];
		a.comments.reply('root', 'Ada', 'A reply', () => 'a', runs);
		expect(b.comments.all()[0]).toMatchObject({ displayRuns: runs, linksEdited: true });
	});
	it('shows a reply without its comment, and leaves out records that are no comment', () => {
		const { a, b } = pair();
		const records = a.session.doc.getMap<unknown>('docx:comments');
		records.set('bad', null);
		records.set('toBad', { id: 'toBad', author: 'M', text: 'x', parentId: 'bad' });
		records.set('orphan', { id: 'orphan', author: 'Ada', text: 'Left', parentId: 'gone' });
		expect(b.comments.reply('orphan', 'Grace', 'Seen', () => 'seen')).toBe(true);
		expect(b.comments.resolve('orphan', true)).toBe(true);
		expect(b.comments.edit('orphan', 'Ada', 'Left', 'Still here')).toBe(true);
		expect(b.comments.reply('bad', 'Grace', 'No', () => 'no')).toBe(false);
		for (const { comments } of [a, b])
			expect(comments.all().map(({ id, text }) => [id, text])).toEqual([
				['orphan', 'Still here'],
				['root', 'Review'],
				['seen', 'Seen'],
				['toBad', 'x'],
			]);
	});
	it('does not enable thread writes for a legacy room without the anchor capability', () => {
		const { a, b } = pair();
		a.session.doc.getMap('docx:identity').delete('comments');
		const legacy = new WordYjsCollaboration(b.session, initial, { documentId: 'source' });
		bindings.push(legacy);
		expect(legacy.sharedComments).toBe(false);
		expect(legacy.comments.reply('root', 'Grace', 'Unsupported', () => 'reply')).toBe(false);
		expect(legacy.comments.resolve('root', true)).toBe(false);
	});
});
