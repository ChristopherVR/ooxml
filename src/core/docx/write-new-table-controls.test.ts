import { expect, it } from 'vitest';
import { cellSourceBlocks } from './cell-blocks';
import {
	createDocument,
	type ContentControl,
	type DocumentModel,
	type Paragraph,
	type Table,
} from './model';
import { loadDocx } from './parse';
import { saveDocx } from './save';

const control = (id: string, tag: string): ContentControl => ({
	id,
	level: 'block',
	kind: 'richText',
	tag,
});
const paragraph = (id: string, text: string, tag?: string): Paragraph => ({
	type: 'paragraph',
	id,
	runs: [{ text }],
	...(tag && { contentControl: control(id === 'p1' ? '11' : '12', tag) }),
});

it('writes the block controls of the paragraphs in a table written from the model', async () => {
	const model: DocumentModel = createDocument();
	const table: Table = {
		type: 'table',
		id: 't0',
		rows: [
			[
				{ paragraphs: [paragraph('p1', 'Springfield', 'City'), paragraph('p2', 'Plain')] },
				{ paragraphs: [paragraph('p3', 'Open', 'Status')] },
			],
		],
	};
	model.blocks = [table, paragraph('p4', 'After')];
	const { model: reopened } = await loadDocx(await saveDocx(model));
	const cells = (reopened.blocks[0] as Table).rows[0]!.map((cell) =>
		cellSourceBlocks(cell).map((block) =>
			block.type === 'paragraph'
				? [block.runs.map((run) => run.text).join(''), block.contentControl?.tag]
				: [],
		),
	);
	expect(cells).toEqual([
		[
			['Springfield', 'City'],
			['Plain', undefined],
		],
		[['Open', 'Status']],
	]);
});
