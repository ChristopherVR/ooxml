import JSZip from 'jszip';
import { expect, it } from 'vitest';
import type { DocumentModel } from '../model';
import { loadDocx } from '../parse';
import { acceptAllRevisions, rejectAllRevisions } from '../revision-commands';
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
