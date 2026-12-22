import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { editVsdx, type VisioEdit } from './edit';
import { parseVsdx } from './parser';
import { cell, fixture, rectangle, section, shape, xml } from './test-fixtures';

const box = (id: string, attributes = '', extra = '') =>
	shape(
		id,
		cell('Width', 2) + cell('Height', 1) + cell('PinX', 2) + cell('PinY', 2) + rectangle + extra,
		attributes,
	);
const remove = (shapeId: string): VisioEdit => ({ type: 'delete-shape', pageId: '0', shapeId });
const comment = (id: string, page = '0') =>
	`<CommentList><CommentEntry ShapeID="${id}" PageID="${page}"/></CommentList>`;
const row = (id: string) =>
	`<DataRecordSets><RowMap RowID="1" ShapeID="${id}" PageID="0"/></DataRecordSets>`;

/** Shape 1 is a stencil shape, 5 an instance of a group master with member 6, 3 a plain shape. */
async function drawing(extra: string, pageCells = '') {
	const bytes = await fixture({
		masters: [
			{ id: '4', shapes: box('9') },
			{ id: '8', shapes: box('10', 'Type="Group"', `<Shapes>${box('11')}</Shapes>`) },
		],
		pages: [
			{
				id: '0',
				contents: `<Shapes>${box('1', 'Master="4"')}${box(
					'5',
					'Master="8" Type="Group"',
					`<Shapes>${shape('6', '', 'MasterShape="11"')}</Shapes>`,
				)}${box('3')}</Shapes>`,
				pageCells,
			},
			{ id: '7', contents: `<Shapes>${box('1')}</Shapes>` },
		],
	});
	const zip = await JSZip.loadAsync(bytes);
	if (extra) zip.file('visio/extra.xml', xml('Extra', extra));
	return zip.generateAsync({ type: 'uint8array' });
}
const left = async (bytes: Uint8Array) =>
	(await parseVsdx(bytes)).pages[0]!.shapes.map((item) => item.id);

describe('what a deletion leaves behind', () => {
	it.each([
		['a comment on a stencil shape', comment('1'), ['1']],
		['a data row of a stencil shape', row('1'), ['1']],
		['a comment on a member of a stencil shape', comment('6'), ['5']],
		['a data row of a member of a stencil shape', row('6'), ['5']],
		['a comment on one of several selected shapes', comment('1'), ['3', '1']],
		['a comment on a plain shape beside a stencil shape', comment('3'), ['1', '3']],
	])('refuses to leave %s without its shape', async (_, extra, ids) => {
		await expect(editVsdx(await drawing(extra), ids.map(remove))).rejects.toMatchObject({
			code: 'EDIT_REFERENCED_DELETE',
		});
	});

	it('refuses while a page cell reads a stencil shape or its member', async () => {
		for (const [read, id] of [
			['1', '1'],
			['6', '5'],
		] as const) {
			const cells = section('User', `<Row N="Far">${cell('Value', 2, `Sheet.${read}!PinX`)}</Row>`);
			await expect(editVsdx(await drawing('', cells), [remove(id)])).rejects.toMatchObject({
				code: 'EDIT_UNSUPPORTED_PACKAGE_DEPENDENCY',
			});
		}
	});

	it.each([comment('1', '7'), comment('3'), row('3'), ''])(
		'deletes a stencil shape that %s does not name',
		async (extra) => {
			const saved = await editVsdx(await drawing(extra), [remove('1'), remove('5')]);
			expect(await left(saved.bytes)).toEqual(['3']);
		},
	);

	it('refuses to delete a lane while a comment names it or a shape in it', async () => {
		const made = await editVsdx(await fixture({ pages: [{ id: '0', contents: '' }] }), [
			{
				type: 'create-swimlanes',
				pageId: '0',
				frameId: '50',
				laneIds: ['51', '52'],
				headings: ['A', 'B'],
				box: { x: 6, y: 5, width: 8, height: 6.35 },
				direction: 'horizontal',
				title: 'Flow',
			},
		]);
		const lane: VisioEdit = { type: 'delete-swimlane', pageId: '0', frameId: '50', laneId: '52' };
		const zip = await JSZip.loadAsync(made.bytes);
		zip.file('visio/extra.xml', xml('Extra', comment('52')));
		const named = await zip.generateAsync({ type: 'uint8array' });
		await expect(editVsdx(named, [lane])).rejects.toMatchObject({ code: 'EDIT_REFERENCED_DELETE' });
		zip.file('visio/extra.xml', xml('Extra', comment('51')));
		const other = await zip.generateAsync({ type: 'uint8array' });
		expect(await left((await editVsdx(other, [lane])).bytes)).not.toContain('52');
	});
});
