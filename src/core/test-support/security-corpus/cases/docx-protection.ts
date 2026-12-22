import { documentParagraphs } from '../../../docx/cell-blocks';
import { loadDocx } from '../../../docx/parse';
import { docx, p } from '../../../docx/test-support/compare-docs';
import type { SecurityCase } from '../case';

// An editable range of a protected document whose end (or whose columns) the reader missed opened
// everything after it for editing, and so did a start with no end at all.
const start = (attributes = '') => `<w:permStart w:id="1" w:edGrp="everyone"${attributes}/>`;
const end = '<w:permEnd w:id="1"/>';
const table = (...rows: string[]) =>
	`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows.join('')}</w:tbl>`;
const row = (name: string) =>
	`<w:tr><w:tc><w:tcPr/>${p(`${name}0`)}</w:tc><w:tc><w:tcPr/>${p(`${name}1`)}</w:tc></w:tr>`;

async function open(body: string): Promise<string[]> {
	const { model } = await loadDocx(await docx(body + p('after')));
	return documentParagraphs(model.blocks).flatMap(({ runs, permissions }) =>
		permissions?.length ? [runs.map((run) => run.text).join('')] : [],
	);
}

export const cases: readonly SecurityCase[] = [
	{
		name: 'an editable range opens no text past its end marker or outside its columns',
		limits: { ms: 5_000, heapMb: 256 },
		run: async () => ({
			betweenRows: await open(start() + table(row('a') + end, row('b'))),
			columns: await open(table(start(' w:colFirst="1" w:colLast="1"') + row('a'), row('b') + end)),
			withoutEnd: await open(start() + table(row('a'))),
		}),
		expected: { betweenRows: ['a0', 'a1'], columns: ['a1', 'b1'], withoutEnd: [] },
	},
];
