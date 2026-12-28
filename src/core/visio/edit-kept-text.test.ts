import { describe, expect, it } from 'vitest';
import type { VisioEdit } from './edit-commands';
import { editVsdx } from './edit';
import { VisioPackage } from './package';
import { parseVsdx } from './parser';
import { cell, fixture, rectangle, shape } from './test-fixtures';

/** Longer than the editor writes, as shape data that holds a web page. */
const LONG = 'x'.repeat(40_000);
const row = (section: string, name: string, cells: string) =>
	`<Section N="${section}"><Row N="${name}">${cells}</Row></Section>`;
const property = (value: string) =>
	row('Property', 'Note', cell('Value', value) + cell('Label', 'Note') + cell('Type', 0));
const page = (contents: string, attributes = '') => ({
	id: '0',
	contents: `<Shapes>${shape('1', contents, attributes)}</Shapes>`,
});
const target = { pageId: '0', shapeId: '1' };
const data = (value: string, label = 'Renamed'): VisioEdit => ({
	type: 'set-shape-data',
	...target,
	row: 'Note',
	data: { label, prompt: '', type: 'string', format: '', value },
});
const edited = async (bytes: Uint8Array, edit: VisioEdit) => {
	const result = await editVsdx(bytes, [edit]);
	const shapes = (await parseVsdx(result.bytes)).pages[0]!.shapes;
	const pkg = await VisioPackage.open(result.bytes);
	return {
		shape: shapes[0]!,
		xml: new TextDecoder().decode(await pkg.readBytes('visio/pages/page1.xml')),
	};
};
const refused = { code: 'INVALID_EDIT' };

describe('texts longer than the editor writes', () => {
	it('stay in a Shape Data row whose label changes', async () => {
		const bytes = await fixture({ pages: [page(rectangle + property(LONG))] });
		const { shape } = await edited(bytes, data(LONG));
		expect(shape.shapeData![0]).toMatchObject({ label: 'Renamed', rawValue: LONG });
		await expect(editVsdx(bytes, [data(`${LONG}y`)])).rejects.toMatchObject(refused);
		await expect(editVsdx(bytes, [data(LONG, LONG)])).rejects.toMatchObject(refused);
	});

	it('stay with their line breaks', async () => {
		const bytes = await fixture({ pages: [page(rectangle + property('one&#xA;two'))] });
		const { shape } = await edited(bytes, data('one\ntwo'));
		expect(shape.shapeData![0]).toMatchObject({ label: 'Renamed', rawValue: 'one\ntwo' });
		await expect(editVsdx(bytes, [data('two\none')])).rejects.toMatchObject({
			code: 'INVALID_EDIT_TEXT',
		});
	});

	it('stay in the row of an instance that has them from its master', async () => {
		const bytes = await fixture({
			masters: [{ id: '2', shapes: shape('5', rectangle + property(LONG)) }],
			pages: [page('', 'Master="2"')],
		});
		const { shape: instance } = await edited(bytes, data(LONG));
		expect(instance.shapeData![0]).toMatchObject({ label: 'Renamed', rawValue: LONG });
		await expect(editVsdx(bytes, [data(`${LONG}y`)])).rejects.toMatchObject(refused);
	});

	it('are refused in a new row', async () => {
		const bytes = await fixture({ pages: [page(rectangle)] });
		await expect(editVsdx(bytes, [data(LONG)])).rejects.toMatchObject(refused);
	});

	it('stay in a hyperlink whose description changes', async () => {
		const address = `https://example.test/${LONG}`;
		const link = row('Hyperlink', 'Row_1', cell('Description', 'Old') + cell('Address', address));
		const bytes = await fixture({ pages: [page(rectangle + link)] });
		const edit = (to: string): VisioEdit => ({
			type: 'set-shape-hyperlink',
			...target,
			row: 'Row_1',
			hyperlink: { address: to, subAddress: '', description: 'New' },
		});
		const { shape } = await edited(bytes, edit(address));
		expect(shape.hyperlinks![0]).toMatchObject({ address, description: 'New' });
		await expect(editVsdx(bytes, [edit(`${address}y`)])).rejects.toMatchObject(refused);
	});

	it.each(['the shape', 'its master'])('stay as the description %s has', async (owner) => {
		const alt = row('User', 'visAltDescription', cell('Value', LONG));
		const bytes =
			owner === 'the shape'
				? await fixture({ pages: [page(rectangle + alt)] })
				: await fixture({
						masters: [{ id: '2', shapes: shape('5', rectangle + alt) }],
						pages: [page('', 'Master="2"')],
					});
		const edit = (description: string): VisioEdit => ({
			type: 'set-shape-alt-text',
			...target,
			title: 'New',
			description,
		});
		const { shape: changed } = await edited(bytes, edit(LONG));
		expect(changed).toMatchObject({ accessibilityTitle: 'New', alternativeText: LONG });
		await expect(editVsdx(bytes, [edit(`${LONG}y`)])).rejects.toMatchObject(refused);
	});
});
