import { editVsdx } from '../../../visio/edit';
import { cell, fixture, rectangle, section, shape } from '../../../visio/test-fixtures';
import type { SecurityCase } from '../case';

export const cases: SecurityCase[] = [
	{
		name: 'the number in the name of a tab stop cell does not size what setting the tabs writes',
		limits: { ms: 3000, heapMb: 128 },
		run: async () => {
			const row = section('Tabs', `<Row IX="0">${cell('Position90000000', 1)}</Row>`);
			const body = `${cell('Width', 4)}${cell('Height', 1)}${rectangle}${row}<Text>a</Text>`;
			const bytes = await fixture({
				pages: [{ id: '0', contents: `<Shapes>${shape('1', body)}</Shapes>` }],
			});
			return editVsdx(bytes, [
				{
					type: 'format-text',
					pageId: '0',
					shapeId: '1',
					tabStops: [{ position: 72, align: 'left' }],
				},
			]).then(
				() => 'saved',
				(error: { code?: string }) => error.code,
			);
		},
		expected: 'UNSUPPORTED_FORMAT_EDIT',
	},
];
