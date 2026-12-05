import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { NS, children, first, parseXml } from '../../xml/index';
import type { CommentMention } from '../model';
import { loadXlsx } from '../read/index';
import { saveXlsx } from '../write/index';
import { commentMentionSpans, sanitizeMentions, shiftMentions } from './comment-mentions';
import { createEditSession } from './session';

const at = { row: 1, col: 1 };
const load = () =>
	loadXlsx(
		new Uint8Array(
			readFileSync(new URL('../__fixtures__/excel-threaded-comments.xlsx', import.meta.url)),
		),
	);
const ada: CommentMention = {
	start: 6,
	length: 4,
	name: 'Ada',
	userId: 'S::ada@example.com::1111',
	providerId: 'AD',
};
const parts = async (bytes: Uint8Array) => {
	const zip = await JSZip.loadAsync(bytes);
	const thread = zip.file(/^xl\/threadedComments\/.*\.xml$/)[0]!;
	return {
		thread: parseXml(await thread.async('string')).documentElement,
		persons: parseXml(await zip.file('xl/persons/person.xml')!.async('string')).documentElement,
		comments: await zip.file(/^xl\/comments.*\.xml$/)[0]?.async('string'),
	};
};

describe('mention helpers', () => {
	it('keeps only mentions that start at an @ inside the text, without overlaps', () => {
		const text = 'Hi @Ada and @Bo';
		const kept = sanitizeMentions(text, [
			{ start: 3, length: 4, name: 'Ada' },
			{ start: 5, length: 3, name: 'overlap' },
			{ start: 4, length: 3, name: 'not at sign' },
			{ start: 12, length: 99, name: 'out of range' },
			{ start: 12, length: 3, name: 'Bo' },
			{ start: 1, length: 1, name: 'too short' },
			{ start: 0, length: 2, name: '  ' },
		]);
		expect(kept.map((m) => m.name)).toEqual(['Ada', 'Bo']);
	});

	it('moves mentions with edits before them and drops the ones an edit touches', () => {
		const before = 'Hi @Ada and @Bo';
		const mentions = sanitizeMentions(before, [
			{ start: 3, length: 4, name: 'Ada' },
			{ start: 12, length: 3, name: 'Bo' },
		]);
		expect(shiftMentions(before, 'Oh hi @Ada and @Bo', mentions).map((m) => m.start)).toEqual([
			6, 15,
		]);
		expect(shiftMentions(before, 'Hi @Ad and @Bo', mentions).map((m) => m.name)).toEqual(['Bo']);
		expect(shiftMentions(before, 'Hi and @Bo', mentions).map((m) => m.name)).toEqual(['Bo']);
	});
});

describe('untrusted names and text', () => {
	it('strips controls, line breaks, bidi overrides and lone surrogates from names', () => {
		const kept = sanitizeMentions('@Ada', [
			{
				start: 0,
				length: 4,
				name: 'A\u0007d\u202Ea\n\uD800',
				userId: 'u\u0000id',
				providerId: 'A\u0085D',
			},
		]);
		expect(kept).toEqual([{ start: 0, length: 4, name: 'Ada', userId: 'uid', providerId: 'AD' }]);
	});

	it('writes well-formed XML for control characters in names, accounts and text', async () => {
		const workbook = await load();
		const session = createEditSession(workbook);
		session.setCommentReply(0, at, 0, 'Hi @Ada', [
			{ start: 3, length: 4, name: 'A\u0007da', userId: 'a\u0001', providerId: 'AD' },
		]);
		session.setCommentReply(0, at, 1, 'Bad \u0007 text');
		const saved = await saveXlsx(workbook);
		const zip = await JSZip.loadAsync(saved);
		for (const entry of zip.file(/\.xml$/)) {
			const xml = await entry.async('string');
			expect(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/.test(xml), entry.name).toBe(false);
		}
		const { persons } = await parts(saved);
		expect(
			children(persons, 'person', NS.tc).some((p) => p.getAttribute('displayName') === 'Ada'),
		).toBe(true);
	});

	it('finds a reply only by its position, never by another key', async () => {
		const workbook = await load();
		const session = createEditSession(workbook);
		for (const index of ['__proto__', 'constructor', '0', -1, 0.5, Number.NaN, 99]) {
			expect(() => Reflect.apply(session.setCommentReply, session, [0, at, index, 'x'])).toThrow(
				RangeError,
			);
		}
		expect(Object.prototype).not.toHaveProperty('text');
		expect(Object.prototype).not.toHaveProperty('mentions');
	});

	it('moves the source mentions with later edits when asked for spans', async () => {
		const workbook = await load();
		const session = createEditSession(workbook);
		session.setCommentReply(0, at, 0, 'Hi @Ada', [{ start: 3, length: 4, name: 'Ada' }]);
		const reloaded = await loadXlsx(await saveXlsx(workbook));
		const next = createEditSession(reloaded);
		const reply = () => reloaded.sheets[0]!.comments[0]!.replies![0]!;
		expect(commentMentionSpans(reply()).map((s) => s.start)).toEqual([3]);
		next.setCommentReply(0, at, 0, 'Oh, hi @Ada');
		const [span] = commentMentionSpans(reply());
		expect(reply().text.slice(span!.start, span!.start + span!.length)).toBe('@Ada');
		next.setCommentReply(0, at, 0, 'Oh, hi @Aa');
		expect(commentMentionSpans(reply())).toEqual([]);
	});
});

describe('adding mentions to threaded comments', () => {
	it('writes a person record and a mention for a new mention, and reads it back', async () => {
		const workbook = await load();
		const session = createEditSession(workbook);
		session.setCommentReply(0, at, 0, 'Hello @Ada!', [{ ...ada, start: 6, length: 4 }]);
		const saved = await saveXlsx(workbook);
		const { thread, persons, comments } = await parts(saved);
		const reply = children(thread, 'threadedComment', NS.tc)[1]!;
		const mention = children(first(reply, 'mentions', NS.tc)!, 'mention', NS.tc);
		expect(mention).toHaveLength(1);
		expect(mention[0]!.getAttribute('startIndex')).toBe('6');
		expect(mention[0]!.getAttribute('length')).toBe('4');
		expect(mention[0]!.getAttribute('mentionId')).toMatch(/^\{[0-9A-F-]{36}\}$/);
		const person = children(persons, 'person', NS.tc).find(
			(p) => p.getAttribute('id') === mention[0]!.getAttribute('mentionpersonId'),
		)!;
		expect(person.getAttribute('displayName')).toBe('Ada');
		expect(person.getAttribute('userId')).toBe('S::ada@example.com::1111');
		expect(person.getAttribute('providerId')).toBe('AD');
		expect(
			Array.from(reply.childNodes)
				.map((n) => (n as Element).localName)
				.filter(Boolean)
				.slice(0, 2),
		).toEqual(['text', 'mentions']);
		expect(comments).toContain('Hello @Ada!');
		const back = await loadXlsx(saved);
		expect(commentMentionSpans(back.sheets[0]!.comments[0]!.replies![0]!)).toEqual([
			{ start: 6, length: 4, name: 'Ada', origin: 'file' },
		]);
		expect(back.sheets[0]!.comments[0]!.replies![0]!.mentions).toBeUndefined();
	});

	it('writes a "None" person named after the mention when the directory gives no account', async () => {
		const workbook = await load();
		createEditSession(workbook).setComment(0, at, '@Ada hi', 'Parity Author', true, [
			{ start: 0, length: 4, name: 'Ada' },
		]);
		const { persons } = await parts(await saveXlsx(workbook));
		const person = children(persons, 'person', NS.tc).find(
			(p) => p.getAttribute('displayName') === 'Ada',
		)!;
		expect(person.getAttribute('userId')).toBe('Ada');
		expect(person.getAttribute('providerId')).toBe('None');
	});

	it('reuses one person record for the same account mentioned twice', async () => {
		const workbook = await load();
		const session = createEditSession(workbook);
		session.setCommentReply(0, at, 0, '@Ada', [
			{ start: 0, length: 4, name: 'Ada', userId: 'a', providerId: 'AD' },
		]);
		session.setCommentReply(0, at, 1, '@Ada', [
			{ start: 0, length: 4, name: 'Ada', userId: 'a', providerId: 'AD' },
		]);
		const { persons } = await parts(await saveXlsx(workbook));
		expect(
			children(persons, 'person', NS.tc).filter((p) => p.getAttribute('displayName') === 'Ada'),
		).toHaveLength(1);
	});

	it('follows later edits around a mention and drops it when its label is edited', async () => {
		const workbook = await load();
		const session = createEditSession(workbook);
		session.setCommentReply(0, at, 0, 'Hello @Ada!', [ada]);
		session.setCommentReply(0, at, 0, 'Oh, hello @Ada!');
		const reply = workbook.sheets[0]!.comments[0]!.replies![0]!;
		expect(reply.mentions?.map((m) => m.start)).toEqual([10]);
		session.setCommentReply(0, at, 0, 'Oh, hello @Aa!');
		expect(workbook.sheets[0]!.comments[0]!.replies![0]!.mentions).toBeUndefined();
		const { thread } = await parts(await saveXlsx(workbook));
		expect(thread.getElementsByTagNameNS(NS.tc, 'mention')).toHaveLength(0);
	});

	it('undoes and redoes a mention', async () => {
		const workbook = await load();
		const session = createEditSession(workbook);
		session.setCommentReply(0, at, 0, 'Hello @Ada!', [ada]);
		expect(workbook.sheets[0]!.comments[0]!.replies![0]!.mentions).toHaveLength(1);
		session.undo();
		expect(workbook.sheets[0]!.comments[0]!.replies![0]!.mentions).toBeUndefined();
		expect(workbook.sheets[0]!.comments[0]!.replies![0]!.text).toBe('First reply');
		session.redo();
		expect(workbook.sheets[0]!.comments[0]!.replies![0]!.mentions).toHaveLength(1);
	});

	it('keeps an imported mention and adds a new one beside it, in position order', async () => {
		const workbook = await load();
		const session = createEditSession(workbook);
		session.setCommentReply(0, at, 0, '@Ada hi', [
			{ start: 0, length: 4, name: 'Ada', userId: 'a', providerId: 'AD' },
		]);
		const first = await saveXlsx(workbook);
		const reloaded = await loadXlsx(first);
		const next = createEditSession(reloaded);
		next.setCommentReply(0, at, 0, '@Ada hi @Bo', [{ start: 8, length: 3, name: 'Bo' }]);
		const { thread } = await parts(await saveXlsx(reloaded));
		const reply = children(thread, 'threadedComment', NS.tc)[1]!;
		const mentions = children(first_(reply), 'mention', NS.tc);
		expect(mentions.map((m) => m.getAttribute('startIndex'))).toEqual(['0', '8']);
		expect(new Set(mentions.map((m) => m.getAttribute('mentionId'))).size).toBe(2);
	});
});

const first_ = (node: Element) => first(node as never, 'mentions', NS.tc)!;
