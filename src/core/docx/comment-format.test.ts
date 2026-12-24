import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { shownCommentContent } from './comment-paragraphs';
import type { Comment, CommentDisplayRun } from './model';
import { loadDocx } from './parse';
import {
	commentDocx as docx,
	COMMENT_PICTURE as PICTURE,
	commentText as text,
} from './test-support/comment-content-fixture';
import { editCommentText, replyToComment } from './ui/comment-commands';
import { checkedComments } from './ui/comment-history';

const LINKS = { rId7: 'https://example.com/a', rId8: 'javascript:alert(1)' };
const link = (id: string, content: string) => `<w:hyperlink r:id="${id}">${content}</w:hyperlink>`;

/** Loads a comment, gives it `now` and `runs`, and reads the saved file again. */
async function edited(body: string, now: string, runs?: readonly CommentDisplayRun[]) {
	const loaded = await loadDocx(await docx(body, LINKS));
	const [comment] = loaded.model.comments!;
	const next = editCommentText(comment!, 'Ada', comment!.text, now, runs)!;
	expect(next).toBeDefined();
	const saved = await loaded.save({ ...loaded.model, comments: [next] });
	const xml = await (await JSZip.loadAsync(saved)).file('word/comments.xml')!.async('string');
	return { comment: comment!, next, xml, again: await loadDocx(saved) };
}
const plain = (runs: readonly CommentDisplayRun[] | undefined) =>
	runs?.filter((run) => run.text !== '\n');

describe('formatting in a comment', () => {
	it('splits a run for its new formats and keeps its other properties', async () => {
		const { xml, again } = await edited(
			`<w:p>${text('one two three', '<w:rPr><w:color w:val="FF0000"/></w:rPr>')}</w:p>`,
			'one two three',
			[
				{ text: 'one ' },
				{ text: 'two', bold: true, italic: true, underline: true, strike: true },
				{ text: ' three' },
			],
		);
		expect(again.model.comments![0]!.text).toBe('one two three');
		expect(again.model.comments![0]!.displayRuns).toEqual([
			{ text: 'one ' },
			{ text: 'two', bold: true, italic: true, underline: true, strike: true },
			{ text: ' three' },
		]);
		expect(xml.match(/w:val="FF0000"/g)).toHaveLength(3);
	});

	it('takes formats away, and changes no run that looks as it should', async () => {
		const bold = '<w:rPr><w:b/><w:u w:val="thick"/></w:rPr>';
		const { xml, again } = await edited(
			`<w:p>${text('bold', bold)}${text(' also', bold)}</w:p>`,
			'bold also',
			[{ text: 'bold' }, { text: ' also', bold: true, underline: true }],
		);
		expect(again.model.comments![0]!.displayRuns).toEqual([
			{ text: 'bold' },
			{ text: ' also', bold: true, underline: true },
		]);
		expect(xml.match(/w:val="thick"/g)).toHaveLength(1);
	});

	it('writes bold and italic for right-to-left text too, and takes both away', async () => {
		const { xml } = await edited(
			`<w:p>${text('\u05d0\u05d1', '<w:rPr><w:rtl/></w:rPr>')}</w:p>`,
			'\u05d0\u05d1',
			[{ text: '\u05d0\u05d1', bold: true, italic: true }],
		);
		for (const name of ['b', 'bCs', 'i', 'iCs']) expect(xml).toContain(`<w:${name}/>`);
		const off = await edited(
			`<w:p>${text('x', '<w:rPr><w:b/><w:bCs/></w:rPr>')}${text('y')}</w:p>`,
			'xy',
			[{ text: 'xy' }],
		);
		expect(off.xml).not.toMatch(/<w:b(Cs)?\/>/);
	});

	it('formats across paragraphs, tabs and breaks, with an edit of the text', async () => {
		const { again } = await edited(
			`<w:p><w:r><w:t>a</w:t><w:tab/><w:t>b</w:t><w:br/><w:t>c</w:t></w:r></w:p><w:p>${text('d')}</w:p>`,
			'a\tb\ncX\nd',
			[{ text: 'a' }, { text: '\tb\ncX\nd', bold: true }],
		);
		const [saved] = again.model.comments!;
		expect(saved!.text).toBe('a\tb\ncX\nd');
		expect(plain(saved!.displayRuns)).toEqual([
			{ text: 'a' },
			{ text: '\tb\ncX', bold: true },
			{ text: 'd', bold: true },
		]);
	});

	it('formats text beside a picture, which stays in its place', async () => {
		const { next, xml, again } = await edited(
			`<w:p>${text('See ')}${PICTURE}${text('here')}</w:p>`,
			'See here',
			[{ text: 'See ' }, { text: 'here', italic: true }],
		);
		expect(xml).toMatch(/See .*r:embed="rId1".*<w:i\/>.*here/s);
		const items = [{ text: 'See ' }, { picture: {} }, { text: 'here', italic: true }];
		for (const [comment, content] of [
			[next, again.model.commentContent!['0']],
			[again.model.comments![0]!, again.model.commentContent!['0']],
		] as const)
			expect(shownCommentContent(comment, content)).toMatchObject([{ items }]);
	});

	it('writes the formats of a comment that is new, and keeps a reply and its state', async () => {
		const loaded = await loadDocx(await docx(`<w:p>${text('old')}</w:p>`));
		const root = { ...loaded.model.comments![0]!, resolved: true };
		const reply: Comment = {
			id: 'new',
			author: 'Ada',
			text: 'a b',
			parentId: root.id,
			displayRuns: [{ text: 'a ' }, { text: 'b', bold: true }],
		};
		const saved = await loaded.save({ ...loaded.model, comments: [root, reply] });
		const [first, second] = (await loadDocx(saved)).model.comments!;
		expect(first).toMatchObject({ text: 'old', resolved: true });
		expect(second).toMatchObject({ parentId: first!.id, displayRuns: reply.displayRuns });
	});

	it('is written for a new reply with a link, and only when it is that of its text', async () => {
		const loaded = await loadDocx(await docx(`<w:p>${text('old')}</w:p>`));
		const comments = loaded.model.comments!;
		const runs = [
			{ text: 'see ' },
			{ text: 'this', link: 'https://example.com/b', italic: true, onclick: 'x' },
			{ text: '\nand', bold: true },
		];
		const answered = replyToComment(
			comments,
			comments[0]!.id,
			'Ada',
			'see this\nand',
			undefined,
			runs,
		);
		const [, reply] = (await loadDocx(await loaded.save({ ...loaded.model, comments: answered })))
			.model.comments!;
		expect(reply!.text).toBe('see this\nand');
		expect(plain(reply!.displayRuns)).toEqual([
			{ text: 'see ' },
			expect.objectContaining({ text: 'this', link: 'https://example.com/b', italic: true }),
			{ text: 'and', bold: true },
		]);
		const other = replyToComment(comments, comments[0]!.id, 'Ada', 'other', undefined, runs);
		expect(other[1]).not.toHaveProperty('displayRuns');
	});
});

describe('links in a comment', () => {
	const body = `<w:p>${text('See ')}${link('rId7', text('the page', '<w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr>'))}${text(' now')}</w:p>`;

	it('can be read, and only one that may be followed shows its target', async () => {
		const { model } = await loadDocx(await docx(body, LINKS));
		expect(model.comments![0]!.textReadOnly).toBeUndefined();
		expect(model.comments![0]!.displayRuns).toEqual([
			{ text: 'See ' },
			{ text: 'the page', link: LINKS.rId7 },
			{ text: ' now' },
		]);
		const unsafe = await loadDocx(await docx(`<w:p>${link('rId8', text('run'))}</w:p>`, LINKS));
		expect(unsafe.model.comments![0]).toMatchObject({ text: 'run' });
		expect(unsafe.model.comments![0]!.displayRuns).toBeUndefined();
	});

	it('stay with their text when it is edited, formatted or split over paragraphs', async () => {
		const { xml, again } = await edited(body, 'See the\nbig page now', [
			{ text: 'See ' },
			{ text: 'the\nbig ', link: LINKS.rId7 },
			{ text: 'page', link: LINKS.rId7, bold: true },
			{ text: ' now' },
		]);
		expect(plain(again.model.comments![0]!.displayRuns)).toEqual([
			{ text: 'See ' },
			{ text: 'the', link: LINKS.rId7 },
			{ text: 'big ', link: LINKS.rId7 },
			{ text: 'page', link: LINKS.rId7, bold: true },
			{ text: ' now' },
		]);
		expect(xml.match(/<w:hyperlink r:id="rId7"/g)).toHaveLength(2);
	});

	it('do not take in what is typed at their edges, in the pane and in the file', async () => {
		const only = `<w:p>${link('rId7', text('page'))}</w:p>`;
		const expected = [{ text: 'a ' }, { text: 'page', link: LINKS.rId7 }, { text: ' b' }];
		const { next, again } = await edited(only, 'a page b');
		expect(next.displayRuns).toEqual(expected);
		expect(again.model.comments![0]!.displayRuns).toEqual(expected);
		const more = await edited(only, 'a page b\nnew');
		expect(plain(more.again.model.comments![0]!.displayRuns)).toEqual([
			...expected,
			{ text: 'new' },
		]);
		const inside = await edited(only, 'paXge');
		expect(inside.again.model.comments![0]!.displayRuns).toEqual([
			{ text: 'paXge', link: LINKS.rId7 },
		]);
	});

	it('go with their text', async () => {
		const { xml, again } = await edited(body, 'See  now');
		expect(again.model.comments![0]!.text).toBe('See  now');
		expect(xml).not.toContain('w:hyperlink');
	});

	const OTHER = 'https://example.com/other?a=1&b=2';

	it('are made, changed and taken away by an edit of them', async () => {
		const { next, xml, again } = await edited(body, 'See the page now', [
			{ text: 'See ', link: OTHER },
			{ text: 'the ', bold: true },
			{ text: 'pa', link: LINKS.rId7 },
			{ text: 'ge', link: OTHER },
			{ text: ' now', link: OTHER },
		]);
		expect(next.linksEdited).toBe(true);
		expect(again.model.comments![0]!.displayRuns).toEqual([
			{ text: 'See ', link: OTHER },
			{ text: 'the ', bold: true },
			{ text: 'pa', link: LINKS.rId7 },
			{ text: 'ge', link: OTHER },
			{ text: ' now', link: OTHER },
		]);
		expect(again.model.comments![0]!.linksEdited).toBeUndefined();
		expect(xml.match(/r:id="rId7"/g)).toHaveLength(1);
		// The last two runs share one link.
		expect(xml.match(/<w:hyperlink /g)).toHaveLength(3);
	});

	it('keeps the rest of a link whose middle leaves it', async () => {
		const { xml, again } = await edited(`<w:p>${link('rId7', text('abc'))}</w:p>`, 'abc', [
			{ text: 'a', link: LINKS.rId7 },
			{ text: 'b' },
			{ text: 'c', link: LINKS.rId7 },
		]);
		expect(again.model.comments![0]!.displayRuns).toEqual([
			{ text: 'a', link: LINKS.rId7 },
			{ text: 'b' },
			{ text: 'c', link: LINKS.rId7 },
		]);
		expect(xml.match(/r:id="rId7"/g)).toHaveLength(2);
	});

	it('are left alone where no edit was one of links', async () => {
		const loaded = await loadDocx(await docx(body, LINKS));
		const displayRuns = [
			{ text: 'See ', link: OTHER },
			{ text: 'the page now', bold: true },
		];
		const comments = [{ ...loaded.model.comments![0]!, displayRuns }];
		const saved = await loaded.save({ ...loaded.model, comments });
		const xml = await (await JSZip.loadAsync(saved)).file('word/comments.xml')!.async('string');
		expect(xml.match(/<w:hyperlink /g)).toHaveLength(1);
		expect(xml).toContain('r:id="rId7"');
	});

	it('go into no tracked change, whatever a record of a co-author says', async () => {
		const tracked = (content: string) =>
			`<w:ins w:id="5" w:author="Ada" w:date="2026-01-01T00:00:00Z">${content}</w:ins>`;
		const loaded = await loadDocx(
			await docx(
				`<w:p>${tracked(text('new '))}${link('rId7', tracked(text('page')))}</w:p>`,
				LINKS,
			),
		);
		const [comment] = loaded.model.comments!;
		expect(comment!.textReadOnly).toBe(true);
		expect(editCommentText(comment!, 'Ada', comment!.text, comment!.text, [])).toBeUndefined();
		const { textReadOnly: _readOnly, ...record } = comment!;
		const displayRuns = [{ text: 'new page', link: OTHER }];
		const comments = [{ ...record, displayRuns, linksEdited: true as const }];
		const saved = await loaded.save({ ...loaded.model, comments });
		const xml = await (await JSZip.loadAsync(saved)).file('word/comments.xml')!.async('string');
		expect(xml.match(/<w:hyperlink /g)).toHaveLength(1);
		expect(xml).not.toMatch(/<w:ins [^>]*><w:hyperlink/);
	});

	it('never go where a link may not', async () => {
		const { again } = await edited(body, 'See the page now', [
			{ text: 'See ', link: 'javascript:alert(1)' },
			{ text: 'the page', link: LINKS.rId7 },
			{ text: ' now' },
		]);
		expect(again.model.comments![0]!.displayRuns![0]).toEqual({ text: 'See ' });
		const loaded = await loadDocx(await docx(body, LINKS));
		const displayRuns = [{ text: 'See the page now', link: 'javascript:alert(1)' }];
		const comments = [{ ...loaded.model.comments![0]!, displayRuns, linksEdited: true as const }];
		const saved = await loadDocx(await loaded.save({ ...loaded.model, comments }));
		expect(saved.model.comments![0]!.displayRuns?.[1]).toEqual({
			text: 'the page',
			link: LINKS.rId7,
		});
	});
});

it('takes from a co-author only formats that a comment has', () => {
	const [comment] = checkedComments({
		id: '1',
		author: 'M',
		text: 'abc',
		linksEdited: 'yes',
		displayRuns: [
			{
				text: 'a',
				bold: true,
				italic: 'yes',
				underline: true,
				underlineStyle: 'x" onclick="y',
				onclick: 'alert(1)',
				link: 'https://example.com',
			},
			{ text: 'b', verticalAlign: 'top', link: 'javascript:alert(1)' },
			{ text: 'c', underlineStyle: 'wavy', link: 'data:text/html,x' },
		],
	});
	expect(comment!.displayRuns).toEqual([
		{ text: 'a', bold: true, underline: true, link: 'https://example.com' },
		{ text: 'b' },
		{ text: 'c' },
	]);
	expect(comment).not.toHaveProperty('linksEdited');
});

it('saves all the text of a comment whose paragraphs a co-author joined', async () => {
	const loaded = await loadDocx(
		await docx(`<w:p>${text('one')}${PICTURE}</w:p><w:p>${text('two')}</w:p>`),
	);
	const { fixedParagraphs: _own, ...comment } = loaded.model.comments![0]!;
	const saved = await loaded.save({
		...loaded.model,
		comments: [{ ...comment, text: 'all new\nin\nthree lines' }],
	});
	const again = await loadDocx(saved);
	expect(again.model.comments![0]!.text).toBe('all new\nin\nthree lines');
	expect(again.model.commentContent!['0']).toHaveLength(2);
});
