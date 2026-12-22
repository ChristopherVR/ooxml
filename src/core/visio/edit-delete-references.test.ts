import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { editVsdx, type VisioEdit } from './edit';
import { VisioPackage } from './package';
import { parseVsdx } from './parser';
import { cell, fixture, rectangle, section, shape, xml } from './test-fixtures';

const box = (id: string, attributes = '', extra = '') =>
	shape(
		id,
		cell('Width', 2) + cell('Height', 1) + cell('PinX', 2) + cell('PinY', 2) + rectangle + extra,
		attributes,
	);
const remove = (shapeId: string): VisioEdit => ({ type: 'delete-shape', pageId: '0', shapeId });
const comment = (shapeId: string, text: string, pageId = '0'): VisioEdit => ({
	type: 'add-comment',
	pageId,
	shapeId,
	author: 'Ada',
	text,
	date: '2026-12-22T00:00:00Z',
});
const link = (shapeId: string, pageId = '0') =>
	`<RowMap RowID="1" PageID="${pageId}" ShapeID="${shapeId}"/>`;

/**
 * Shape 1 is a stencil shape, 5 an instance of a group master with member 6, 3 a plain shape and
 * 20 a plain group with member 21. Page 7 has shapes of its own.
 */
async function drawing(pageCells = '', extra = '') {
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
				)}${box('3')}${box('20', 'Type="Group"', `<Shapes>${box('21')}</Shapes>`)}</Shapes>`,
				pageCells,
			},
			{ id: '7', contents: `<Shapes>${box('1')}${box('3')}</Shapes>` },
		],
	});
	if (!extra) return bytes;
	const zip = await JSZip.loadAsync(bytes);
	zip.file('visio/extra.xml', xml('Extra', extra));
	return zip.generateAsync({ type: 'uint8array' });
}
/** Comments with a reply on, and a data row linked to, each of these shapes and page 7's. */
async function named(bytes: Uint8Array, ids: readonly string[]) {
	const commented = await editVsdx(bytes, [
		...ids.flatMap((id) => [comment(id, `on ${id}`), comment(id, `reply ${id}`)]),
		comment('1', 'other page', '7'),
	]);
	const imported = await editVsdx(commented.bytes, [
		{
			type: 'import-data-recordset',
			pageId: '0',
			name: 'servers.csv',
			columns: [{ name: 'Name', label: 'Name', type: 'string' }],
			rows: [['Web']],
		},
	]);
	const zip = await JSZip.loadAsync(imported.bytes);
	const path = 'visio/data/recordsets.xml';
	const sets = await zip.file(path)!.async('string');
	const conflicts = ids.map((id) => link(id).replace('RowMap', 'RefreshConflict')).join('');
	const rows = ids.map((id) => link(id)).join('') + link('1', '7') + conflicts;
	zip.file(path, sets.replace('</DataRecordSet>', `${rows}</DataRecordSet>`));
	return zip.generateAsync({ type: 'uint8array' });
}
async function names(bytes: Uint8Array) {
	const pkg = await VisioPackage.open(bytes);
	const sets = new TextDecoder().decode(await pkg.readBytes('visio/data/recordsets.xml'));
	return {
		comments: ((await parseVsdx(bytes)).comments ?? []).map((item) => item.text),
		rows: [...sets.matchAll(/<RowMap\b[^>]*\bPageID="(\d+)"[^>]*\bShapeID="(\d+)"/g)].map(
			(match) => `${match[1]}/${match[2]}`,
		),
		conflicts: (sets.match(/<RefreshConflict\s/g) ?? []).length,
		sets: (sets.match(/<DataRecordSet\s/g) ?? []).length,
	};
}
const left = async (bytes: Uint8Array) =>
	(await parseVsdx(bytes)).pages[0]!.shapes.map((item) => item.id);

describe('what a deletion takes along', () => {
	it.each([
		['a stencil shape', ['1'], ['1']],
		['a member of a stencil shape', ['6'], ['5']],
		['a plain shape', ['3'], ['3']],
		['a member of a plain group', ['21'], ['20']],
		['shapes of a mixed selection', ['1', '3', '6'], ['3', '1', '5']],
	])('removes the comments and data links of %s, replies included', async (_, on, ids) => {
		const bytes = await named(await drawing(), on);
		const saved = await editVsdx(bytes, ids.map(remove));
		expect(await names(saved.bytes)).toEqual({
			comments: ['other page'],
			rows: ['7/1'],
			conflicts: 0,
			sets: 1,
		});
		expect(saved.changedParts).toEqual(
			expect.arrayContaining(['visio/comments.xml', 'visio/data/recordsets.xml']),
		);
	});

	it('keeps those of the shapes that stay, and touches no part without need', async () => {
		const bytes = await named(await drawing(), ['3']);
		const saved = await editVsdx(bytes, [remove('1'), remove('5')]);
		expect(await left(saved.bytes)).toEqual(['3', '20']);
		expect(await names(saved.bytes)).toEqual({
			comments: ['on 3', 'reply 3', 'other page'],
			rows: ['0/3', '7/1'],
			conflicts: 1,
			sets: 1,
		});
		expect(saved.changedParts).not.toContain('visio/comments.xml');
	});

	it('gives a new shape with the freed ID nothing of the old one', async () => {
		const bytes = await named(await drawing(), ['3']);
		const { bytes: gone } = await editVsdx(bytes, [remove('3')]);
		const again = await editVsdx(gone, [
			{ type: 'create-rectangle', pageId: '0', shapeId: '3', x: 1, y: 1, width: 1, height: 1 },
		]);
		expect((await names(again.bytes)).comments).toEqual(['other page']);
	});

	it.each(['3', '20'])('hands those of shape %s to the shape that replaces it', async (id) => {
		const bytes = await named(await drawing(), [id === '20' ? '21' : id]);
		const replaced = { ...remove(id), replacedBy: { pageId: '7', shapeId: '1' } } as VisioEdit;
		const saved = await editVsdx(bytes, [replaced]);
		expect(await names(saved.bytes)).toMatchObject({ rows: ['7/1', '7/1'], conflicts: 1 });
		const { comments } = await parseVsdx(saved.bytes);
		expect(comments!.map((item) => `${item.pageId}/${item.shapeId}`)).toEqual(
			comments!.map(() => '7/1'),
		);
		expect(comments).toHaveLength(3);
	});

	it('removes them when the replacement is not there, and refuses one that is no ID', async () => {
		const bytes = await named(await drawing(), ['3']);
		const replacedBy = (shapeId: unknown) =>
			[{ ...remove('3'), replacedBy: { pageId: '0', shapeId } }] as VisioEdit[];
		expect((await names((await editVsdx(bytes, replacedBy('99'))).bytes)).comments).toEqual([
			'other page',
		]);
		for (const shapeId of ['0', '1/2', 7, null])
			await expect(editVsdx(bytes, replacedBy(shapeId))).rejects.toMatchObject({
				code: 'INVALID_EDIT',
			});
	});

	it('removes those of a deleted page', async () => {
		const bytes = await named(await drawing(), ['3']);
		const saved = await editVsdx(bytes, [{ type: 'delete-page', pageId: '7' }]);
		expect(await names(saved.bytes)).toMatchObject({
			comments: ['on 3', 'reply 3'],
			rows: ['0/3'],
		});
	});

	it('removes those of a lane and keeps those of the lane beside it', async () => {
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
		const noted = await editVsdx(made.bytes, [comment('51', 'stays'), comment('52', 'goes')]);
		const saved = await editVsdx(noted.bytes, [
			{ type: 'delete-swimlane', pageId: '0', frameId: '50', laneId: '52' },
		]);
		expect(await left(saved.bytes)).not.toContain('52');
		expect((await parseVsdx(saved.bytes)).comments!.map((item) => item.text)).toEqual(['stays']);
	});

	it('deletes a step of the sample flowchart that a data row is linked to', async () => {
		const sample = new URL(
			'../../../samples/visio/order-to-delivery-flowchart.vsdx',
			import.meta.url,
		);
		const saved = await editVsdx(new Uint8Array(readFileSync(sample)), [remove('13')]);
		expect(await left(saved.bytes)).not.toContain('13');
	});
});

describe('what keeps a stencil shape', () => {
	it.each(['1', '6'])('is other metadata that names shape %s', async (id) => {
		const bytes = await drawing('', `<Sync ShapeID="${id}" PageID="0"/>`);
		await expect(editVsdx(bytes, [remove('1'), remove('5')])).rejects.toMatchObject({
			code: 'EDIT_REFERENCED_DELETE',
		});
	});

	it.each([
		['1', 'Sheet.1!PinX'],
		['6', 'Sheet.6!PinX'],
		['1', 'NOSUCH(Sheet.1!PinX'],
		['1', 'SETATREF(Sheet.1!PinX)'],
	])('is a page formula that names shape %s: %s', async (id, formula) => {
		const cells = section('User', `<Row N="Far">${cell('Value', 2, formula)}</Row>`);
		await expect(
			editVsdx(await drawing(cells), [remove(id === '6' ? '5' : id)]),
		).rejects.toMatchObject({ code: 'EDIT_UNSUPPORTED_PACKAGE_DEPENDENCY' });
	});

	it.each([
		'RUNADDON(&quot;x&quot;)',
		'DEPENDSON(PageWidth)',
		'SETATREF(Sheet.3!PinX)',
		'NOSUCH(1',
	])('is not a page formula that names none of the removed shapes: %s', async (formula) => {
		const cells = section('User', `<Row N="Far">${cell('Value', 2, formula)}</Row>`);
		const saved = await editVsdx(await drawing(cells), [remove('1'), remove('5')]);
		expect(await left(saved.bytes)).toEqual(['3', '20']);
	});
});
