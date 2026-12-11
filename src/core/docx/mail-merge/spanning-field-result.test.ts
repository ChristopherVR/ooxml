import { describe, expect, it } from 'vitest';
import { documentParagraphs } from '../cell-blocks';
import { loadDocx, mergeFields } from '../index';
import type { Block, TextRun } from '../model';
import { code, complex, marker, paragraph, run, simple, template } from './test-fixture';

const token = (item: TextRun) =>
	item.fieldChar ?? (item.fieldCode === undefined ? item.text : `code:${item.fieldCode.trim()}`);
const shape = (blocks: readonly Block[]) =>
	blocks.map((block) =>
		block.type === 'paragraph'
			? block.runs.map(token).filter(Boolean)
			: block.rows.map((row) =>
					row.map((cell) =>
						cell.paragraphs.map((p) => p.runs.map((r) => r.text).join('')).join('\n'),
					),
				),
	);
/** The ids of the runs between "before " and " after", which all belong to the field. */
const fieldIds = (blocks: readonly Block[]) =>
	new Set(
		documentParagraphs(blocks)
			.flatMap((item) => item.runs)
			.slice(1, -1)
			.map((item) => item.fieldInstanceId),
	);

const cell = (text: string) => `<w:tc><w:p>${run(text)}</w:p></w:tc>`;
const TABLE_XML = `<w:tbl><w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid><w:tr>${cell('A')}${cell('B')}</w:tr><w:tr>${cell('1')}${cell('2')}</w:tr></w:tbl>`;
const TABLE_HTML = '<table><tr><td>A</td><td>B</td></tr><tr><td>1</td><td>2</td></tr></table>';
const TABLE = [
	['A', 'B'],
	['1', '2'],
];
/** A MERGEFIELD whose saved result is a table, as Word keeps it. */
const SPANNING =
	paragraph(run('before ') + marker('begin') + code(' MERGEFIELD Summary ') + marker('separate')) +
	TABLE_XML +
	paragraph(marker('end') + run(' after'));
const SPANNING_SHAPE = [
	['before ', 'begin', 'code:MERGEFIELD Summary', 'separate'],
	TABLE,
	['end', ' after'],
];
const ONE_PARAGRAPH = (value: string) => [
	['before ', 'begin', 'code:MERGEFIELD Summary', 'separate', value, 'end', ' after'],
];

describe('a MERGEFIELD whose result spans a table', () => {
	it('replaces the whole result with a text value and keeps the field', async () => {
		const doc = await template(SPANNING);
		const { model, results } = await mergeFields(doc.model, { values: { Summary: 'X' } });
		expect(results).toEqual([{ name: 'Summary', story: 'body', status: 'filled' }]);
		expect(shape(model.blocks)).toEqual(ONE_PARAGRAPH('X'));
		const reopened = await loadDocx(await doc.save(model));
		expect(shape(reopened.model.blocks)).toEqual(ONE_PARAGRAPH('X'));
		expect(fieldIds(reopened.model.blocks).size).toBe(1);
	});

	it('replaces the field and its result with the value when fields are unlinked', async () => {
		const doc = await template(SPANNING);
		const { model } = await mergeFields(doc.model, { values: { Summary: 'X' } }, { unlink: true });
		expect(shape(model.blocks)).toEqual([['before ', 'X', ' after']]);
	});

	it('keeps its saved result for a missing value with missing: keep', async () => {
		const doc = await template(SPANNING);
		const { model, results } = await mergeFields(doc.model, { values: {} }, { missing: 'keep' });
		expect(results).toEqual([
			{ name: 'Summary', story: 'body', status: 'missing', reason: 'no value named "Summary"' },
		]);
		expect(shape(model.blocks)).toEqual(SPANNING_SHAPE);
	});

	it('takes a block HTML value as its new result with htmlBlocks: field-result', async () => {
		const doc = await template(SPANNING);
		const { model } = await mergeFields(
			doc.model,
			{ values: { Summary: '<table><tr><td>C</td></tr></table>' }, html: ['Summary'] },
			{ htmlBlocks: 'field-result' },
		);
		expect(shape(model.blocks)).toEqual([SPANNING_SHAPE[0], [['C']], SPANNING_SHAPE[2]]);
	});
});

describe('htmlBlocks: field-result', () => {
	const COMPLEX = complex(code(' MERGEFIELD Summary '), 'saved');
	const PARAGRAPHS_SHAPE = [SPANNING_SHAPE[0], ['A'], ['B'], SPANNING_SHAPE[2]];
	it.each([
		{ kind: 'complex', field: COMPLEX, value: 'a table', html: TABLE_HTML },
		{ kind: 'simple', field: simple('MERGEFIELD Summary'), value: 'a table', html: TABLE_HTML },
		{ kind: 'complex', field: COMPLEX, value: 'paragraphs', html: '<p>A</p><p>B</p>' },
	])('keeps a $kind field around $value', async ({ field, html }) => {
		const expected = html === TABLE_HTML ? SPANNING_SHAPE : PARAGRAPHS_SHAPE;
		const doc = await template(paragraph(run('before ') + field + run(' after')));
		const data = { values: { Summary: html }, html: ['Summary'] };
		const { model } = await mergeFields(doc.model, data, { htmlBlocks: 'field-result' });
		expect(shape(model.blocks)).toEqual(expected);
		expect(fieldIds(model.blocks).size).toBe(1);

		const reopened = await loadDocx(await doc.save(model));
		expect(shape(reopened.model.blocks)).toEqual(expected);
		const ids = fieldIds(reopened.model.blocks);
		expect(ids.size).toBe(1);
		expect([...ids][0]).toBeDefined();

		const again = await mergeFields(reopened.model, { values: { Summary: 'X' } });
		expect(shape(again.model.blocks)).toEqual(ONE_PARAGRAPH('X'));
	});

	it('leaves the default unchanged: a block HTML value replaces the field', async () => {
		const doc = await template(paragraph(run('before ') + COMPLEX + run(' after')));
		const data = { values: { Summary: TABLE_HTML }, html: ['Summary'] };
		const { model } = await mergeFields(doc.model, data);
		expect(shape(model.blocks).slice(0, 2)).toEqual([['before ', ' after'], TABLE]);
	});
});
