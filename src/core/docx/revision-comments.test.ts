import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import type { DocumentModel } from './model';
import { loadDocx } from './parse';
import {
	acceptAllRevisions,
	acceptRevision,
	listRevisions,
	rejectAllRevisions,
	rejectRevision,
} from './revision-commands';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const W15 = 'http://schemas.microsoft.com/office/word/2012/wordml';
const CID = 'http://schemas.microsoft.com/office/word/2016/wordml/cid';
const CEX = 'http://schemas.microsoft.com/office/word/2018/wordml/cex';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const P = 'http://schemas.openxmlformats.org/package/2006/relationships';
const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
const MS = 'http://schemas.microsoft.com/office';
const WML = 'application/vnd.openxmlformats-officedocument.wordprocessingml';

const ref = (id: number, revised = '') =>
	`<w:commentRangeEnd w:id="${id}"/><w:r${revised}><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="${id}"/></w:r>`;
const del = (id: number, content: string) =>
	`<w:del w:id="${id}" w:author="Bob" w:date="2026-12-10T00:00:00Z">${content}</w:del>`;
const ins = (id: number, content: string) =>
	`<w:ins w:id="${id}" w:author="Bob" w:date="2026-12-10T00:00:00Z">${content}</w:ins>`;
const text = (value: string) => `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;
const deleted = (value: string) =>
	`<w:r><w:delText xml:space="preserve">${value}</w:delText></w:r>`;

/** Comments 0 (Alice, "Parent") and 1 (Bob's reply to it), with "Keep" (2) on the first word. */
async function withThread(paragraph: string): Promise<Uint8Array> {
	const notes = [
		{ author: 'Alice', text: 'Parent', paraId: '0000000A', durable: '1000000A' },
		{ author: 'Bob', text: 'Reply', paraId: '0000000B', durable: '1000000B', parent: '0000000A' },
		{ author: 'Alice', text: 'Keep', paraId: '0000000C', durable: '1000000C' },
	];
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		`<Types xmlns="${CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>` +
			`<Override PartName="/word/document.xml" ContentType="${WML}.document.main+xml"/>` +
			['comments', 'commentsExtended', 'commentsIds', 'commentsExtensible', 'people']
				.map((name) => `<Override PartName="/word/${name}.xml" ContentType="${WML}.${name}+xml"/>`)
				.join('') +
			'</Types>',
	);
	zip.file(
		'_rels/.rels',
		`<Relationships xmlns="${P}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`,
	);
	zip.file(
		'word/_rels/document.xml.rels',
		`<Relationships xmlns="${P}">` +
			`<Relationship Id="c1" Type="${R}/comments" Target="comments.xml"/>` +
			`<Relationship Id="c2" Type="${MS}/2011/relationships/commentsExtended" Target="commentsExtended.xml"/>` +
			`<Relationship Id="c3" Type="${MS}/2016/09/relationships/commentsIds" Target="commentsIds.xml"/>` +
			`<Relationship Id="c4" Type="${MS}/2018/08/relationships/commentsExtensible" Target="commentsExtensible.xml"/>` +
			`<Relationship Id="c5" Type="${MS}/2011/relationships/people" Target="people.xml"/>` +
			'</Relationships>',
	);
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body><w:p>${paragraph}</w:p><w:sectPr/></w:body></w:document>`,
	);
	zip.file(
		'word/comments.xml',
		`<w:comments xmlns:w="${W}" xmlns:w14="${W14}">` +
			notes
				.map(
					(note, id) =>
						`<w:comment w:id="${id}" w:author="${note.author}"><w:p w14:paraId="${note.paraId}"><w:r><w:t>${note.text}</w:t></w:r></w:p></w:comment>`,
				)
				.join('') +
			'</w:comments>',
	);
	zip.file(
		'word/commentsExtended.xml',
		`<w15:commentsEx xmlns:w15="${W15}">` +
			notes
				.map(
					(note) =>
						`<w15:commentEx w15:paraId="${note.paraId}"${note.parent ? ` w15:paraIdParent="${note.parent}"` : ''} w15:done="0"/>`,
				)
				.join('') +
			'</w15:commentsEx>',
	);
	zip.file(
		'word/commentsIds.xml',
		`<w16cid:commentsIds xmlns:w16cid="${CID}">` +
			notes
				.map(
					(note) =>
						`<w16cid:commentId w16cid:paraId="${note.paraId}" w16cid:durableId="${note.durable}"/>`,
				)
				.join('') +
			'</w16cid:commentsIds>',
	);
	zip.file(
		'word/commentsExtensible.xml',
		`<w16cex:commentsExtensible xmlns:w16cex="${CEX}">` +
			notes
				.map(
					(note) =>
						`<w16cex:commentExtensible w16cex:durableId="${note.durable}" w16cex:dateUtc="2026-12-10T00:00:00Z"/>`,
				)
				.join('') +
			'</w16cex:commentsExtensible>',
	);
	zip.file(
		'word/people.xml',
		`<w15:people xmlns:w15="${W15}"><w15:person w15:author="Alice"/><w15:person w15:author="Bob"/></w15:people>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}

const KEEP = `<w:commentRangeStart w:id="2"/>${text('Alpha')}${ref(2)}${text(' ')}`;
const THREAD_START = '<w:commentRangeStart w:id="0"/><w:commentRangeStart w:id="1"/>';

/** The whole commented range deleted, as Word 16 saves it: the reference runs inside `w:del`. */
const WHOLE_RANGE_DELETED =
	KEEP +
	THREAD_START +
	del(
		10,
		deleted('beta gamma') + ref(0, ' w:rsidDel="1"') + ref(1, ' w:rsidDel="1"') + deleted(' '),
	) +
	text('delta.');

/** Only "beta " of the commented "beta gamma" deleted. */
const PART_DELETED =
	KEEP +
	THREAD_START +
	del(10, deleted('beta ')) +
	text('gamma') +
	ref(0) +
	ref(1) +
	text(' delta.');

/** A comment on "NEW " that a tracked insertion added. */
const ON_INSERTION =
	KEEP + THREAD_START + ins(10, text('NEW ')) + ref(0) + ref(1) + text('beta gamma delta.');

const commentTexts = (model: DocumentModel) => (model.comments ?? []).map((c) => c.text);

function anchoredText(model: DocumentModel, id: string): string {
	return model.blocks
		.flatMap((block) => (block.type === 'paragraph' ? block.runs : []))
		.filter((run) => run.commentIds?.includes(id))
		.map((run) => run.text)
		.join('');
}

async function saveParts(bytes: Uint8Array, resolve: (model: DocumentModel) => DocumentModel) {
	const loaded = await loadDocx(bytes);
	const saved = await JSZip.loadAsync(await loaded.save(resolve(loaded.model)));
	const read = (name: string) => saved.file(`word/${name}.xml`)!.async('string');
	return {
		document: await read('document'),
		comments: await read('comments'),
		extended: await read('commentsExtended'),
		ids: await read('commentsIds'),
		extensible: await read('commentsExtensible'),
		people: await read('people'),
		reloaded: (await loadDocx(await saved.generateAsync({ type: 'uint8array' }))).model,
	};
}

const count = (xml: string, tag: string) => xml.split(`<${tag} `).length - 1;

describe('resolving a revision that holds a comment range (Word 16, measured through COM)', () => {
	it('accepting a deletion of the whole range deletes the comment and its replies', async () => {
		const { model } = await loadDocx(await withThread(WHOLE_RANGE_DELETED));
		expect(commentTexts(model)).toEqual(['Parent', 'Reply', 'Keep']);
		const accepted = acceptAllRevisions(model);
		expect(commentTexts(accepted)).toEqual(['Keep']);
		const id = listRevisions(model)[0]!.id;
		expect(commentTexts(acceptRevision(model, id))).toEqual(['Keep']);
	});

	it('saves the accepted deletion without orphaned comment entries', async () => {
		const parts = await saveParts(await withThread(WHOLE_RANGE_DELETED), (model) =>
			acceptAllRevisions(model),
		);
		expect(parts.document).not.toMatch(/w:id="[01]"/);
		expect(count(parts.document, 'w:commentRangeStart')).toBe(1);
		expect(count(parts.document, 'w:commentReference')).toBe(1);
		expect(count(parts.comments, 'w:comment')).toBe(1);
		expect(parts.comments).toContain('Keep');
		expect(count(parts.extended, 'w15:commentEx')).toBe(1);
		expect(parts.extended).not.toContain('0000000A');
		expect(count(parts.ids, 'w16cid:commentId')).toBe(1);
		expect(count(parts.extensible, 'w16cex:commentExtensible')).toBe(1);
		// The people part is left as it is, as Word leaves it.
		expect(count(parts.people, 'w15:person')).toBe(2);
		expect(commentTexts(parts.reloaded)).toEqual(['Keep']);
		expect(anchoredText(parts.reloaded, parts.reloaded.comments![0]!.id)).toBe('Alpha');
	});

	it('accepting a deletion of part of the range keeps the comment on the text left', async () => {
		const { model } = await loadDocx(await withThread(PART_DELETED));
		const accepted = acceptAllRevisions(model);
		expect(commentTexts(accepted)).toEqual(['Parent', 'Reply', 'Keep']);
		expect(anchoredText(accepted, '0')).toBe('gamma');
		const parts = await saveParts(await withThread(PART_DELETED), acceptAllRevisions);
		expect(commentTexts(parts.reloaded)).toEqual(['Parent', 'Reply', 'Keep']);
		expect(count(parts.extended, 'w15:commentEx')).toBe(3);
	});

	it('rejecting a deletion of the whole range keeps the comment', async () => {
		const { model } = await loadDocx(await withThread(WHOLE_RANGE_DELETED));
		const rejected = rejectAllRevisions(model);
		expect(commentTexts(rejected)).toEqual(['Parent', 'Reply', 'Keep']);
		expect(anchoredText(rejected, '0')).toBe('beta gamma');
	});

	it('rejecting an insertion that holds the whole range deletes the comment and its replies', async () => {
		const { model } = await loadDocx(await withThread(ON_INSERTION));
		expect(commentTexts(rejectAllRevisions(model))).toEqual(['Keep']);
		const id = listRevisions(model)[0]!.id;
		expect(commentTexts(rejectRevision(model, id))).toEqual(['Keep']);
		// Accepting it keeps the comment.
		expect(commentTexts(acceptAllRevisions(model))).toEqual(['Parent', 'Reply', 'Keep']);
		const parts = await saveParts(await withThread(ON_INSERTION), rejectAllRevisions);
		expect(count(parts.comments, 'w:comment')).toBe(1);
		expect(count(parts.ids, 'w16cid:commentId')).toBe(1);
	});

	it('a filtered accept that leaves the deletion alone keeps the comment', async () => {
		const { model } = await loadDocx(await withThread(WHOLE_RANGE_DELETED));
		expect(commentTexts(acceptAllRevisions(model, { authors: ['Alice'] }))).toEqual([
			'Parent',
			'Reply',
			'Keep',
		]);
	});
});
