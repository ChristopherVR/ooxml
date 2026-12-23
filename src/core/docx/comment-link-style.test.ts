import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import type { CommentDisplayRun } from './model';
import { loadDocx } from './parse';
import { commentDocx, commentText as text } from './test-support/comment-content-fixture';
import { editCommentText } from './ui/comment-commands';
import { WORD_NS } from './xml';

const LINKS = { rId7: 'https://example.com/a' };
const OTHER = 'https://example.com/other';
const styled = (style: string) => `<w:rPr><w:rStyle w:val="${style}"/></w:rPr>`;
const linked = (content: string) => `<w:hyperlink r:id="rId7">${content}</w:hyperlink>`;

/** Edits the one comment of a file and gives the parts of the saved file. */
async function edited(body: string, runs: readonly CommentDisplayRun[], styles?: string) {
	const source = await JSZip.loadAsync(await commentDocx(body, LINKS));
	if (styles !== undefined) {
		source.file('word/styles.xml', `<w:styles xmlns:w="${WORD_NS}">${styles}</w:styles>`);
		const rels = 'word/_rels/document.xml.rels';
		source.file(
			rels,
			(await source.file(rels)!.async('string')).replace(
				'</Relationships>',
				'<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>',
			),
		);
	}
	const loaded = await loadDocx(await source.generateAsync({ type: 'uint8array' }));
	const [comment] = loaded.model.comments!;
	const now = runs.map((run) => run.text).join('');
	const next = editCommentText(comment!, 'Ada', comment!.text, now, runs)!;
	const saved = await loaded.save({ ...loaded.model, comments: [next] });
	const zip = await JSZip.loadAsync(saved);
	const part = async (path: string) => (await zip.file(path)?.async('string')) ?? '';
	return {
		comments: await part('word/comments.xml'),
		styles: await part('word/styles.xml'),
		again: await loadDocx(saved),
	};
}

describe('the Hyperlink style of links in a comment', () => {
	it('is given to a new link, and defined as Word defines it when the file lacks it', async () => {
		const { comments, styles, again } = await edited(
			`<w:p>${text('See this page', '<w:rPr><w:color w:val="FF0000"/></w:rPr>')}</w:p>`,
			[{ text: 'See ' }, { text: 'this', link: OTHER }, { text: ' page' }],
			'<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>',
		);
		expect(comments).toMatch(
			/<w:hyperlink [^>]*><w:r><w:rPr><w:rStyle w:val="Hyperlink"\/><w:color w:val="FF0000"\/>/,
		);
		expect(comments.match(/w:rStyle/g)).toHaveLength(1);
		expect(styles).toMatch(
			/w:styleId="Hyperlink"><w:name w:val="Hyperlink"\/>.*w:themeColor="hyperlink"\/><w:u w:val="single"\/>/,
		);
		expect(styles).toContain('w:styleId="Normal"');
		expect(again.model.comments![0]!.displayRuns).toEqual([
			{ text: 'See ' },
			{ text: 'this', link: OTHER },
			{ text: ' page' },
		]);
	});

	it('is the one the file has, under the id of a localized Word', async () => {
		const own =
			'<w:style w:type="character" w:styleId="Hipervnculo"><w:name w:val="Hyperlink"/></w:style>';
		const { comments, styles } = await edited(
			`<w:p>${text('page')}</w:p>`,
			[{ text: 'page', link: OTHER }],
			own,
		);
		expect(comments).toContain('<w:rStyle w:val="Hipervnculo"/>');
		expect(styles.match(/<w:style /g)).toHaveLength(1);
	});

	it('goes with a link that is removed; another style of the text stays', async () => {
		const body = `<w:p>${linked(text('one ', styled('Hyperlink')) + text('two', styled('Strong')))}</w:p>`;
		const { comments, styles } = await edited(body, [{ text: 'one two' }]);
		expect(comments).not.toContain('w:hyperlink');
		expect(comments).not.toContain('Hyperlink');
		expect(comments).toContain('<w:rStyle w:val="Strong"/>');
		// Nothing uses the style now, so none is defined.
		expect(styles).not.toContain('Hyperlink');
	});

	it('stays on the part of a link that is kept, and leaves text of another style alone', async () => {
		const body = `<w:p>${linked(text('the page', styled('Hyperlink')))}${text(' now', styled('Emphasis'))}</w:p>`;
		const { comments } = await edited(body, [
			{ text: 'the ' },
			{ text: 'page', link: LINKS.rId7 },
			{ text: ' now', link: OTHER },
		]);
		expect(comments.match(/<w:rStyle w:val="Hyperlink"\/>/g)).toHaveLength(1);
		expect(comments).toMatch(
			/<w:hyperlink r:id="rId7"[^>]*><w:r><w:rPr><w:rStyle w:val="Hyperlink"/,
		);
		expect(comments.match(/<w:rStyle w:val="Emphasis"\/>/g)).toHaveLength(1);
	});

	it('is left out where another style has its id', async () => {
		const { comments, styles } = await edited(
			`<w:p>${text('page')}</w:p>`,
			[{ text: 'page', link: OTHER }],
			'<w:style w:type="paragraph" w:customStyle="1" w:styleId="Hyperlink"><w:name w:val="Mine"/></w:style>',
		);
		expect(comments).toContain('<w:hyperlink ');
		expect(comments).not.toContain('w:rStyle');
		expect(styles.match(/<w:style /g)).toHaveLength(1);
	});
});
