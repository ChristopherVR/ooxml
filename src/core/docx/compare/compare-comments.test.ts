import JSZip from 'jszip';
import { expect, it } from 'vitest';
import type { DocumentModel } from '../model';
import { loadDocx } from '../parse';
import { acceptAllRevisions, listRevisions, rejectAllRevisions } from '../revision-commands';
import { COMPARE_OPTIONS, docx } from '../test-support/compare-docs';
import { compareDocuments } from './compare';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const P = 'http://schemas.openxmlformats.org/package/2006/relationships';

async function withComment(body: string, comment: string) {
	const zip = await JSZip.loadAsync(
		await docx(
			'<w:p><w:r><w:t xml:space="preserve">Clause </w:t></w:r><w:commentRangeStart w:id="0"/>' +
				'<w:r><w:t>' +
				body +
				'</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>',
		),
	);
	zip.file(
		'word/comments.xml',
		'<w:comments xmlns:w="' +
			W +
			'"><w:comment w:id="0" w:author="Reviewer">' +
			'<w:p><w:r><w:t>' +
			comment +
			'</w:t></w:r></w:p></w:comment></w:comments>',
	);
	zip.file(
		'word/_rels/document.xml.rels',
		'<Relationships xmlns="' +
			P +
			'">' +
			'<Relationship Id="comments" Type="' +
			R +
			'/comments" Target="comments.xml"/></Relationships>',
	);
	return zip.generateAsync({ type: 'uint8array' });
}

function anchors(model: DocumentModel) {
	return model.blocks.flatMap((block) =>
		block.type === 'paragraph'
			? block.runs
					.filter((run) => run.text)
					.flatMap(
						(run) =>
							run.commentIds?.map((id) => [
								run.text,
								model.comments?.find((comment) => comment.id === id)?.text,
							]) ?? [],
					)
			: [],
	);
}

it('keeps the original comment on deleted text without stealing a reused revised id', async () => {
	const original = await withComment('Old', 'Original note');
	const revised = await withComment('New', 'Revised note');
	const result = await compareDocuments(original, revised, COMPARE_OPTIONS);
	expect(anchors(result.model)).toEqual([
		['Old', 'Original note'],
		['New', 'Revised note'],
	]);
	expect(new Set(result.model.comments?.map((comment) => comment.id)).size).toBe(2);
	const zip = await JSZip.loadAsync(result.bytes);
	expect(await zip.file('word/comments.xml')!.async('string')).toContain('Original note');
	for (const [resolve, text, comment] of [
		[acceptAllRevisions, 'New', 'Revised note'],
		[rejectAllRevisions, 'Old', 'Original note'],
	] as const) {
		const loaded = await loadDocx(result.bytes);
		const reloaded = await loadDocx(await loaded.save(resolve(loaded.model)));
		expect(anchors(reloaded.model)).toEqual([[text, comment]]);
	}
});

it('unions two independent comments at an unchanged anchor outside Accept and Reject', async () => {
	const old = await withComment('Word', 'Original note');
	const updated = await withComment('Word', 'Revised note');
	const result = await compareDocuments(old, updated, COMPARE_OPTIONS);
	expect(result.notCompared).not.toContain('comments');
	expect(listRevisions(result.model)).toEqual([]);
	const values = [
		['Word', 'Original note'],
		['Word', 'Revised note'],
	];
	expect(anchors(result.model)).toEqual(expect.arrayContaining(values));
	expect(anchors(result.model)).toHaveLength(2);
	for (const resolve of [acceptAllRevisions, rejectAllRevisions]) {
		const loaded = await loadDocx(result.bytes);
		const reopened = await loadDocx(await loaded.save(resolve(loaded.model)));
		expect(anchors(reopened.model)).toEqual(expect.arrayContaining(values));
		expect(anchors(reopened.model)).toHaveLength(2);
		expect(listRevisions(reopened.model)).toEqual([]);
	}
});

it('preserves a comment removed from the revised file at the original character offsets', async () => {
	const withAnchor = await withComment('Word', 'Original note');
	const oneRun = await docx('<w:p><w:r><w:t>Clause Word</w:t></w:r></w:p>');
	for (const reversed of [false, true]) {
		const result = await compareDocuments(
			reversed ? oneRun : withAnchor,
			reversed ? withAnchor : oneRun,
			COMPARE_OPTIONS,
		);
		expect(result.notCompared).not.toContain('comments');
		expect(listRevisions(result.model)).toEqual([]);
		expect(anchors(result.model)).toEqual([['Word', 'Original note']]);
	}
});

it('deduplicates an unchanged plain comment even when its timestamp differs', async () => {
	const original = await withComment('Word', 'Same note');
	const revised = await JSZip.loadAsync(original);
	const part = await revised.file('word/comments.xml')!.async('string');
	revised.file(
		'word/comments.xml',
		part.replace('w:id="0"', 'w:id="0" w:date="2001-02-03T00:00:00Z"'),
	);
	const result = await compareDocuments(
		original,
		await revised.generateAsync({ type: 'uint8array' }),
		COMPARE_OPTIONS,
	);
	expect(result.notCompared).not.toContain('comments');
	expect(anchors(result.model)).toEqual([['Word', 'Same note']]);
});

it('carries a rich original comment over with its formatting', async () => {
	const original = await JSZip.loadAsync(await withComment('Word', 'Formatted note'));
	const part = await original.file('word/comments.xml')!.async('string');
	original.file('word/comments.xml', part.replace('<w:r><w:t>', '<w:r><w:rPr><w:b/></w:rPr><w:t>'));
	const revised = await docx('<w:p><w:r><w:t>Clause Word</w:t></w:r></w:p>');
	const result = await compareDocuments(
		await original.generateAsync({ type: 'uint8array' }),
		revised,
		COMPARE_OPTIONS,
	);
	expect(result.notCompared).not.toContain('comments');
	expect(anchors(result.model)).toEqual([['Word', 'Formatted note']]);
	const xml = await (
		await JSZip.loadAsync(result.bytes)
	)
		.file('word/comments.xml')!
		.async('string');
	expect(xml).toMatch(/<w:b\/><\/w:rPr><w:t>Formatted note/);
});

it('keeps only the revised comments when compareComments is off', async () => {
	const original = await withComment('Old', 'Original note');
	const revised = await withComment('New', 'Revised note');
	const result = await compareDocuments(original, revised, {
		...COMPARE_OPTIONS,
		compareComments: false,
	});
	expect(result.notCompared).toContain('comments');
	expect(anchors(result.model)).toEqual([['New', 'Revised note']]);
	expect(result.model.comments?.map((comment) => comment.text)).toEqual(['Revised note']);
	for (const [resolve, text] of [
		[acceptAllRevisions, 'Clause New'],
		[rejectAllRevisions, 'Clause Old'],
	] as const) {
		const loaded = await loadDocx(result.bytes);
		const reloaded = await loadDocx(await loaded.save(resolve(loaded.model)));
		const block = reloaded.model.blocks[0];
		expect(block?.type === 'paragraph' && block.runs.map((run) => run.text).join('')).toBe(text);
		expect(listRevisions(reloaded.model)).toEqual([]);
	}
});
