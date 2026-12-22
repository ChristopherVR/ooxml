import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import {
	editedCommentParagraphs,
	shownCommentContent,
	splitCommentParagraphs,
	withCommentParagraphs,
} from './comment-paragraphs';
import type { CommentBlock } from './comment-content-model';
import type { Comment } from './model';
import { loadDocx } from './parse';
import {
	commentCell as cell,
	commentDocx as docx,
	COMMENT_PICTURE as PICTURE,
	COMMENT_PNG as PNG,
	commentText as text,
} from './test-support/comment-content-fixture';
import { editCommentText } from './ui/comment-commands';

const RICH = `<w:p>${text('See ')}${PICTURE}${text('here', '<w:rPr><w:b/></w:rPr>')}</w:p><w:tbl><w:tblPr/><w:tblGrid/><w:tr>${cell('one')}${cell('two')}</w:tr></w:tbl><w:p>${text('end')}</w:p>`;

describe('comments with pictures and tables', () => {
	it('reads what they show, with the picture’s bytes', async () => {
		const { model, media } = await loadDocx(await docx(RICH));
		const [comment] = model.comments!;
		expect(comment!.text).toBe('See here\none\ntwo\nend');
		expect(comment!.textReadOnly).toBeUndefined();
		expect(comment!.fixedParagraphs).toEqual([8, 3, 3, 3]);
		const line = (value: string): CommentBlock => ({ kind: 'paragraph', items: [{ text: value }] });
		expect(model.commentContent!['0']).toEqual([
			{
				kind: 'paragraph',
				items: [
					{ text: 'See ' },
					{
						picture: {
							partName: 'word/media/image1.png',
							contentType: 'image/png',
							widthPx: 20,
							heightPx: 10,
							altText: 'A map',
						},
					},
					{ text: 'here', bold: true },
				],
			},
			{ kind: 'table', rows: [[[line('one')], [line('two')]]] },
			line('end'),
		]);
		expect(media!.get('word/media/image1.png')).toEqual(PNG);
	});

	it('saves an edit of the text around them', async () => {
		const loaded = await loadDocx(await docx(RICH));
		const [comment] = loaded.model.comments!;
		const edited = editCommentText(
			comment!,
			'Ada',
			comment!.text,
			'Look here\none\nand a half\ntwo\nend',
		)!;
		expect(edited.fixedParagraphs).toEqual([9, 14, 3, 3]);
		const shown = shownCommentContent(edited, loaded.model.commentContent!['0'])!;
		expect(shown[1]).toMatchObject({
			rows: [[[{ items: [{ text: 'one\nand a half' }] }], [{ items: [{ text: 'two' }] }]]],
		});
		const saved = await loaded.save({ ...loaded.model, comments: [edited] });
		const xml = await (await JSZip.loadAsync(saved)).file('word/comments.xml')!.async('string');
		expect(xml).toContain('r:embed="rId1"');
		expect(xml).toMatch(/<w:tbl>.*and a half.*<\/w:tc>.*two.*<\/w:tbl>/s);
		const again = await loadDocx(saved);
		expect(again.model.comments![0]!.text).toBe(edited.text);
		expect(again.model.comments![0]!.fixedParagraphs).toEqual(edited.fixedParagraphs);
	});

	it('refuses an edit that removes or joins their paragraphs', async () => {
		const { model } = await loadDocx(await docx(RICH));
		const [comment] = model.comments!;
		expect(
			editCommentText(comment!, 'Ada', comment!.text, 'See here\nonetwo\nend'),
		).toBeUndefined();
	});

	it('blanks the paragraphs whose lines are deleted whole, and keeps the table', async () => {
		const loaded = await loadDocx(await docx(RICH));
		const [comment] = loaded.model.comments!;
		const edited = editCommentText(comment!, 'Ada', comment!.text, 'See here\ntwo')!;
		expect(edited.text).toBe('See here\n\ntwo\n');
		expect(edited.fixedParagraphs).toEqual([8, 0, 3, 0]);
		const saved = await loaded.save({ ...loaded.model, comments: [edited] });
		const again = await loadDocx(saved);
		expect(again.model.comments![0]!.text).toBe(edited.text);
		expect(again.model.commentContent!['0']!.map(({ kind }) => kind)).toEqual([
			'paragraph',
			'table',
			'paragraph',
		]);
	});

	it('refuses to guess which of two equal lines was deleted', () => {
		const comment: Comment = { id: '0', author: 'A', text: 'x\n1\n1', fixedParagraphs: [1, 1, 1] };
		expect(withCommentParagraphs(comment, 'x\n1')).toBeUndefined();
		const blank: Comment = { ...comment, text: 'x\n\n1', fixedParagraphs: [1, 0, 1] };
		expect(withCommentParagraphs(blank, 'x\n1')).toBeUndefined();
	});

	it('keeps a comment with a field read only, and still shows its picture', async () => {
		const field = `<w:p><w:fldSimple w:instr="DATE">${text('today')}</w:fldSimple>${PICTURE}</w:p>`;
		const { model } = await loadDocx(await docx(field));
		expect(model.comments![0]!.textReadOnly).toBe(true);
		expect(shownCommentContent(model.comments![0]!, model.commentContent!['0'])).toMatchObject([
			{ items: [{ text: 'today' }, { picture: { altText: 'A map' } }] },
		]);
	});

	it.each([undefined, [1], [999]])(
		'saves every paragraph when a co-author sends text without their places (%j)',
		async (fixedParagraphs) => {
			const loaded = await loadDocx(await docx(`<w:p>${PICTURE}</w:p><w:p>${text('end')}</w:p>`));
			const { fixedParagraphs: _own, ...comment } = loaded.model.comments![0]!;
			const saved = await loaded.save({
				...loaded.model,
				comments: [{ ...comment, text: 'short', ...(fixedParagraphs && { fixedParagraphs }) }],
			});
			const xml = await (await JSZip.loadAsync(saved)).file('word/comments.xml')!.async('string');
			expect(xml).toContain('r:embed="rId1"');
			expect(xml.match(/<w:p[ >]/g)).toHaveLength(2);
			expect((await loadDocx(saved)).model.comments![0]!.text).toContain('short');
		},
	);

	it('leaves a plain comment as it was', async () => {
		const { model } = await loadDocx(await docx(`<w:p>${text('plain')}</w:p>`));
		expect(model.commentContent).toBeUndefined();
		expect(model.comments![0]!.fixedParagraphs).toBeUndefined();
	});
});

describe('the paragraphs of an edited comment', () => {
	it('gives new lines to the paragraph they are typed in', () => {
		expect(editedCommentParagraphs(['a', 'b'], 'a\nb\nc')).toEqual(['a', 'b\nc']);
		expect(editedCommentParagraphs(['a\nx', 'b'], 'q\nx\nz')).toEqual(['q\nx', 'z']);
		expect(editedCommentParagraphs(['ab', 'c'], 'abc')).toBeUndefined();
		// As many lines as before, but the first two cells were joined.
		expect(editedCommentParagraphs(['a', 'b', 'c'], 'ab\nc\nnew')).toBeUndefined();
	});

	it('takes only lengths that fit the text', () => {
		expect(splitCommentParagraphs('a\nbc', [1, 2])).toEqual(['a', 'bc']);
		expect(splitCommentParagraphs('a\nbc', [2, 1])).toBeUndefined();
		expect(splitCommentParagraphs('a\nbc', [1])).toBeUndefined();
		const stale: Comment = { id: '0', author: 'A', text: 'new', fixedParagraphs: [9] };
		expect(
			shownCommentContent(stale, [{ kind: 'paragraph', items: [{ text: 'old' }] }]),
		).toBeUndefined();
	});
});
