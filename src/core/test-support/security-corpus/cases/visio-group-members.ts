// An instance with many shapes of its own must not be searched again for each member of its master.
import { parseVsdx } from '../../../visio';
import { fixture, shape } from '../../../visio/test-fixtures';
import type { SecurityCase } from '../case';

const COUNT = 20_000;
const members = (first: number) =>
	`<Shapes>${Array.from({ length: COUNT }, (_, index) => shape(String(first + index), '')).join('')}</Shapes>`;

export const cases: readonly SecurityCase[] = [
	{
		name: 'the members of a stencil shape are matched with those on the page in one go',
		limits: { ms: 2_500, heapMb: 512 },
		async run() {
			const model = await parseVsdx(
				await fixture({
					masters: [{ id: '1', shapes: shape('5', members(100_000), 'Type="Group"') }],
					pages: [
						{
							id: '0',
							contents: `<Shapes>${shape('1', members(500_000), 'Type="Group" Master="1"')}</Shapes>`,
						},
					],
				}),
			);
			return model.pages[0]!.shapes[0]!.children.length;
		},
		expected: 2 * COUNT,
	},
];
