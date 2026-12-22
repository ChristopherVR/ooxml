import {
	createDocument,
	saveDocx,
	type Block,
	type Comment,
	type DocumentModel,
} from '../../../docx';
import { ownMarkup, withOwnMarkup } from '../../../docx/ui/shared-markup';
import JSZip from 'jszip';
import type { SecurityCase } from '../case';

const NS =
	'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
	'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const field = '<w:fldSimple w:instr=" INCLUDETEXT &quot;a.docx&quot; "/>';
const comment: Comment = {
	id: '0',
	author: 'Ada',
	text: 'note',
	contentXml: `<w:comment ${NS}><w:p>${field}<w:hyperlink r:id="rId1"/></w:p></w:comment>`,
	contentRelationships: {
		rId1: {
			type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink',
			target: 'https://example.invalid/',
		},
	},
};

/** A paragraph with a drawing whose markup is a field and a link, for a note and a header. */
const drawing: Block = {
	type: 'paragraph',
	id: 'p1',
	runs: [
		{ text: 'note' },
		{
			text: '',
			image: {
				relId: '',
				partName: '',
				contentType: '',
				widthPx: 10,
				heightPx: 10,
				unsupported: 'Shape',
				altText: 'drawing',
				sourceXml: `<w:r ${NS}>${field}<w:hyperlink r:id="rId1"/></w:r>`,
				sourceRelationships: comment.contentRelationships!,
			},
		},
	],
};

/** Which of the texts are in a part of the file that saving `model` gives. */
async function found(shared: Partial<DocumentModel>): Promise<string[]> {
	const model = withOwnMarkup({ ...createDocument(), ...shared }, ownMarkup());
	const zip = await JSZip.loadAsync(await saveDocx(model));
	const parts = await Promise.all(
		Object.values(zip.files)
			.filter((file) => !file.dir)
			.map((file) => file.async('string')),
	);
	return ['INCLUDETEXT', 'example.invalid', '>note<'].filter((text) =>
		parts.some((part) => part.includes(text)),
	);
}

// In a shared document a co-author can put any value into the fields of the model that saving
// copies as markup, fields and external relationships included.
export const cases: readonly SecurityCase[] = [
	{
		name: 'a comment from a room is saved as its text, without its own markup or relationships',
		limits: { ms: 3_000, heapMb: 128 },
		run: () => found({ comments: [comment] }),
		expected: ['>note<'],
	},
	{
		name: 'a drawing of a note from a room is saved without its own markup or relationships',
		limits: { ms: 3_000, heapMb: 128 },
		run: () => found({ footnotes: [{ id: '1', blocks: [drawing] }] }),
		expected: ['>note<'],
	},
];
