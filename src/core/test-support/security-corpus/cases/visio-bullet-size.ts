import { loadVisio } from '../../../visio/load';
import { cell, fixture, rectangle, section, shape } from '../../../visio/test-fixtures';
import { assertViewableDocument } from '../../../visio/ui/scene-validation';
import type { SecurityCase } from '../case';

export const cases: readonly SecurityCase[] = [
	{
		name: 'a bullet of a damaged size does not keep a drawing from opening',
		limits: { ms: 3000, heapMb: 128 },
		run: async () => {
			const rows = [-1e9, 1e9].map(
				(size, index) =>
					`<Row IX="${index}">${cell('Bullet', 1)}${cell('BulletFontSize', size)}</Row>`,
			);
			const text = '<Text><pp IX="0"/>a\n<pp IX="1"/>b</Text>';
			const body = `${cell('Width', 4)}${cell('Height', 1)}${rectangle}${section('Paragraph', rows.join(''))}${text}`;
			const model = await loadVisio(
				await fixture({ pages: [{ id: '0', contents: `<Shapes>${shape('1', body)}</Shapes>` }] }),
			);
			assertViewableDocument(model);
			return model.pages[0]!.shapes[0]!.text.paragraphs!.map(({ bullet }) => bullet!.fontSize);
		},
		expected: [100, 100],
	},
];
