// The parsed form of a formula is many times its text, and an edit keeps the formulas of the whole
// drawing: a file of a few hundred kilobytes with long, different formulas took gigabytes.
import { editVsdx, parseVsdx } from '../../../visio';
import { cell, fixture, shape } from '../../../visio/test-fixtures';
import type { SecurityCase } from '../case';

const MiB = 1024 * 1024;

export const cases: readonly SecurityCase[] = [
	{
		name: 'the parsed formulas of a drawing are charged to the memory an edit may take',
		limits: { ms: 9_000, heapMb: 448 },
		async run() {
			const rows = Array.from(
				{ length: 20_000 },
				(_, at) => `<Row N="r${at}">${cell('Value', 1, `1+${at}${'+1'.repeat(240)}`)}</Row>`,
			);
			const contents =
				shape('1', ['PinX', 'PinY', 'Width', 'Height'].map((name) => cell(name, 1)).join('')) +
				shape('2', `<Section N="User">${rows.join('')}</Section>`);
			const bytes = await fixture({
				pages: [{ id: '0', contents: `<Shapes>${contents}</Shapes>` }],
			});
			const limits = { maxXmlHeapBytes: 128 * MiB };
			const { diagnostics } = await parseVsdx(bytes, { limits });
			const edit = await editVsdx(
				bytes,
				[{ type: 'move-shape', pageId: '0', shapeId: '1', x: 2, y: 2 }],
				{ limits },
			).then(
				() => 'saved',
				(error: { code?: string }) => error.code,
			);
			return { readOnly: diagnostics.some(({ code }) => code === 'edit-size-limit'), edit };
		},
		expected: { readOnly: true, edit: 'LIMIT_XML_MEMORY' },
	},
];
