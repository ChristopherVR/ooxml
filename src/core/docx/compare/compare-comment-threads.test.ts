import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import type { DocumentModel } from '../model';
import { loadDocx } from '../parse';
import { acceptAllRevisions, rejectAllRevisions } from '../revision-commands';
import { COMPARE_OPTIONS, docx } from '../test-support/compare-docs';
import { compareDocuments } from './compare';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const W15 = 'http://schemas.microsoft.com/office/word/2012/wordml';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const P = 'http://schemas.openxmlformats.org/package/2006/relationships';

interface Note {
	author: string;
	text: string;
	parent?: number;
}

/** A plain paragraph, or one whose `marked` word carries the comments `ids`. */
const para = (text: string, marked?: string, ids: number[] = []) => {
	if (!marked) return `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
	const [before, after] = text.split(marked) as [string, string];
	return (
		`<w:p><w:r><w:t xml:space="preserve">${before}</w:t></w:r>` +
		ids.map((id) => `<w:commentRangeStart w:id="${id}"/>`).join('') +
		`<w:r><w:t>${marked}</w:t></w:r>` +
		ids.map((id) => `<w:commentRangeEnd w:id="${id}"/>`).join('') +
		ids.map((id) => `<w:r><w:commentReference w:id="${id}"/></w:r>`).join('') +
		`<w:r><w:t xml:space="preserve">${after}</w:t></w:r></w:p>`
	);
};

async function withComments(body: string, notes: Note[]): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(await docx(body));
	const paraId = (index: number) => (index + 1).toString(16).padStart(8, '0').toUpperCase();
	zip.file(
		'word/comments.xml',
		`<w:comments xmlns:w="${W}" xmlns:w14="${W14}">` +
			notes
				.map(
					(note, index) =>
						`<w:comment w:id="${index}" w:author="${note.author}"><w:p w14:paraId="${paraId(index)}"><w:r><w:t>${note.text}</w:t></w:r></w:p></w:comment>`,
				)
				.join('') +
			'</w:comments>',
	);
	zip.file(
		'word/commentsExtended.xml',
		`<w15:commentsEx xmlns:w15="${W15}">` +
			notes
				.map(
					(note, index) =>
						`<w15:commentEx w15:paraId="${paraId(index)}"${note.parent === undefined ? '' : ` w15:paraIdParent="${paraId(note.parent)}"`} w15:done="0"/>`,
				)
				.join('') +
			'</w15:commentsEx>',
	);
	zip.file(
		'word/_rels/document.xml.rels',
		`<Relationships xmlns="${P}"><Relationship Id="c" Type="${R}/comments" Target="comments.xml"/>` +
			`<Relationship Id="x" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="commentsExtended.xml"/></Relationships>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}

/** Each comment as [anchored text, comment text, parent comment text]. */
function anchors(model: DocumentModel) {
	const byId = new Map((model.comments ?? []).map((comment) => [comment.id, comment]));
	return model.blocks.flatMap((block, index) =>
		block.type === 'paragraph'
			? block.runs
					.filter((run) => run.text)
					.flatMap(
						(run) =>
							run.commentIds?.map((id) => [
								index,
								run.text,
								byId.get(id)?.text,
								byId.get(byId.get(id)?.parentId ?? '')?.text,
							]) ?? [],
					)
			: [],
	);
}

async function resolved(bytes: Uint8Array, mode: 'accept' | 'reject') {
	const loaded = await loadDocx(bytes);
	const model =
		mode === 'accept' ? acceptAllRevisions(loaded.model) : rejectAllRevisions(loaded.model);
	return (await loadDocx(await loaded.save(model))).model;
}

describe('compareDocuments comment threads and anchors', () => {
	it('keeps an original thread with its reply, as Word does', async () => {
		const original = await withComments(
			para('Same clause here.', 'clause', [0, 1]) + para('Second paragraph stays.'),
			[
				{ author: 'Alice', text: 'Question' },
				{ author: 'Bob', text: 'Reply', parent: 0 },
			],
		);
		const revised = await withComments(
			para('Same clause here.') + para('Second paragraph changed.'),
			[],
		);
		const result = await compareDocuments(original, revised, COMPARE_OPTIONS);
		expect(result.notCompared).not.toContain('comments');
		const expected = [
			[0, 'clause', 'Question', undefined],
			[0, 'clause', 'Reply', 'Question'],
		];
		// A reply's range is listed first so it closes after its parent's, as Word needs.
		expect(anchors(result.model)).toEqual([...expected].reverse());
		for (const mode of ['accept', 'reject'] as const)
			expect(anchors(await resolved(result.bytes, mode))).toEqual([...expected].reverse());
	});

	it('does not repeat a thread both documents have unchanged', async () => {
		const notes = [
			{ author: 'Alice', text: 'Question' },
			{ author: 'Bob', text: 'Reply', parent: 0 },
		];
		const body = para('Same clause here.', 'clause', [0, 1]);
		const result = await compareDocuments(
			await withComments(body + para('Old ending.'), notes),
			await withComments(body + para('New ending.'), notes),
			COMPARE_OPTIONS,
		);
		expect(result.notCompared).not.toContain('comments');
		expect(result.model.comments).toHaveLength(2);
	});

	it('keeps comments on repeated paragraphs at their own copy', async () => {
		const original = await withComments(
			para('Repeat me please.') + para('Middle words.') + para('Repeat me please.', 'me', [0]),
			[{ author: 'Alice', text: 'On second copy' }],
		);
		const revised = await withComments(
			para('Repeat me please.', 'Repeat', [0]) + para('Middle words.') + para('Repeat me please.'),
			[{ author: 'Alice', text: 'On first copy' }],
		);
		const result = await compareDocuments(original, revised, COMPARE_OPTIONS);
		expect(result.notCompared).not.toContain('comments');
		expect(anchors(result.model)).toEqual([
			[0, 'Repeat', 'On first copy', undefined],
			[2, 'me', 'On second copy', undefined],
		]);
	});

	it('keeps a comment on unchanged words of an edited paragraph', async () => {
		const original = await withComments(para('Alpha beta gamma delta.', 'gamma', [0]), [
			{ author: 'Alice', text: 'On gamma' },
		]);
		const revised = await withComments(para('Alpha BETA gamma delta.'), []);
		const result = await compareDocuments(original, revised, COMPARE_OPTIONS);
		expect(result.notCompared).not.toContain('comments');
		for (const model of [
			result.model,
			await resolved(result.bytes, 'accept'),
			await resolved(result.bytes, 'reject'),
		])
			expect(anchors(model)).toEqual([[0, 'gamma', 'On gamma', undefined]]);
	});
});
