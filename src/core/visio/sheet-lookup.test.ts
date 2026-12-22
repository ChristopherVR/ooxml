import { expect, it } from 'vitest';
import { readVisioPageCells } from './sheet-lookup';
import { cell, fixture, shape } from './test-fixtures';

it('calls a cell of an instance member local only where the page writes it', async () => {
	const box = cell('PinX', 1) + cell('PinY', 1) + cell('Width', 1) + cell('Height', 1);
	const bytes = await fixture({
		masters: [
			{
				id: '2',
				shapes: shape(
					'5',
					`${box}<Shapes>${shape('6', box, 'Type="Shape"')}${shape('7', box, 'Type="Shape"')}</Shapes>`,
					'Type="Group"',
				),
			},
		],
		pages: [
			{
				id: '0',
				contents: `<Shapes>${shape(
					'1',
					`${cell('PinX', 4) + cell('PinY', 4)}<Shapes>${shape('2', cell('PinX', 3), 'Type="Shape" MasterShape="6"')}</Shapes>`,
					'Type="Group" Master="2"',
				)}</Shapes>`,
			},
		],
	});
	const read = await readVisioPageCells(bytes, '0');
	expect(read('1', 'PinX')).toMatchObject({ local: true, result: 4 });
	expect(read('1', 'Width')).toMatchObject({ local: false, result: 1 });
	expect(read('2', 'PinX')).toMatchObject({ local: true, result: 3 });
	expect(read('2', 'PinY')).toMatchObject({ local: false, result: 1 });
});
