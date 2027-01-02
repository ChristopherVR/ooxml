import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { editVsdx, type VisioEdit } from './edit';
import { cell, fixture, rectangle, section, shape } from './test-fixtures';

// Each text as Visio 16 saved it after the same change, with the picture `0.00 u`.
const pins = cell('PinX', 3) + cell('PinY', 6);
const box = pins + cell('Width', 4) + cell('Height', 2) + rectangle;
const unit = (node: string, name: string) => node.replace('/>', ` U="${name}"/>`);
const field = (formula: string, value: number, of: string, words: string, picture = '0.00 u') =>
	section(
		'Field',
		`<Row IX="0">${unit(cell('Value', value, formula), of)}${cell('Format', picture)}</Row>`,
	) + `<Text>A <fld IX="0">${words}</fld> B</Text>`;
const weight = unit(cell('LineWeight', 1 / 72), 'PT');
const on = { pageId: '0', shapeId: '1' };
const thick: VisioEdit = { ...on, type: 'format-shape', lineWeight: 3 };

async function savedText(shapes: string, edit: VisioEdit): Promise<string> {
	const bytes = await fixture({ pages: [{ id: '0', contents: `<Shapes>${shapes}</Shapes>` }] });
	const page = await (
		await JSZip.loadAsync((await editVsdx(bytes, [edit])).bytes)
	)
		.file('visio/pages/page1.xml')!
		.async('string');
	return /<Text>.*<\/Text>/s.exec(page)![0];
}

describe('words of the fields whose value follows an edit', () => {
	it.each<[string, string, VisioEdit, string]>([
		[
			'the size of its own text',
			shape(
				'1',
				box +
					section('Character', `<Row IX="0">${unit(cell('Size', 0.25), 'PT')}</Row>`) +
					field('Char.Size', 0.25, 'PT', '18.00 pt.'),
			),
			{ ...on, type: 'format-text', fontSize: 20 },
			'20.00 pt.',
		],
		[
			'its own line',
			shape('1', box + weight + field('LineWeight', 1 / 72, 'PT', '1.00 pt.')),
			thick,
			'3.00 pt.',
		],
		[
			'its own width',
			shape('1', box + field('Width', 4, 'IN', '4.00 in.')),
			{ ...on, type: 'resize-shape', width: 5, height: 2 },
			'5.00 in.',
		],
		[
			'the line of another shape',
			shape('1', box + weight) +
				shape('2', box + field('Sheet.1!LineWeight', 1 / 72, 'PT', '1.00 pt.')),
			thick,
			'3.00 pt.',
		],
		[
			'the place of another shape',
			shape('1', box) + shape('2', box + field('Sheet.1!PinX', 3, 'IN', '3.00 in.')),
			{ ...on, type: 'move-shape', x: 5, y: 6 },
			'5.00 in.',
		],
		[
			'another shape through a cell of its own',
			shape('1', box + weight) +
				shape(
					'2',
					box +
						section(
							'User',
							`<Row N="A">${unit(cell('Value', 1 / 72, 'Sheet.1!LineWeight'), 'PT')}</Row>`,
						) +
						field('User.A', 1 / 72, 'PT', '1.00 pt.'),
				),
			thick,
			'3.00 pt.',
		],
	])('writes them for %s', async (_, shapes, edit, words) => {
		expect(await savedText(shapes, edit)).toBe(`<Text>A <fld IX="0">${words}</fld> B</Text>`);
	});

	it('leaves the words of a field that nothing changed, or whose picture is not known', async () => {
		const still = shape('1', box + weight + field('Height', 2, 'IN', 'two'));
		expect(await savedText(still, thick)).toContain('>two</fld>');
		const unknown = shape('1', box + field('Width', 4, 'IN', '4 wide', '{{odd}}'));
		expect(
			await savedText(unknown, { ...on, type: 'resize-shape', width: 5, height: 2 }),
		).toContain('>4 wide</fld>');
	});
});
