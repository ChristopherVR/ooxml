import { loadVisio } from '../../../visio/load';
import { cell, fixture, rectangle, shape } from '../../../visio/test-fixtures';
import type { SecurityCase } from '../case';

export const cases: readonly SecurityCase[] = [
	{
		name: 'the name of a custom pattern does not grow with the text it is made of',
		limits: { ms: 3000, heapMb: 192 },
		run: async () => {
			const text = 'a'.repeat(20_000);
			const own = (name: string, value: string) =>
				`<Section N="User"><Row N="${name}"><Cell N="Value" V="${value}" U="STR"/></Row></Section>`;
			const joined = 'USE(SUBSTITUTE(User.t,&quot;a&quot;,User.t))';
			const body = `${cell('Width', 1)}${cell('Height', 1)}<Cell N="LinePattern" V="254" F="${joined}"/>${own('t', text)}${rectangle}`;
			const shapes = Array.from({ length: 30 }, (_, index) => shape(String(index + 1), body));
			const model = await loadVisio(
				await fixture({ pages: [{ id: '0', contents: `<Shapes>${shapes.join('')}</Shapes>` }] }),
			);
			return model.pages[0]!.shapes.length;
		},
		expected: 30,
	},
	{
		name: 'a joined pattern name too long for a string does not keep a drawing from opening',
		limits: { ms: 3000, heapMb: 192 },
		run: async () => {
			const nested = (depth: number): string =>
				depth
					? `SUBSTITUTE(${nested(depth - 1)},&quot;a&quot;,&quot;${'a'.repeat(200)}&quot;)`
					: '&quot;aaaa&quot;';
			const body = `${cell('Width', 1)}${cell('Height', 1)}<Cell N="LinePattern" V="254" F="USE(${nested(5)})"/>${rectangle}`;
			const model = await loadVisio(
				await fixture({ pages: [{ id: '0', contents: `<Shapes>${shape('1', body)}</Shapes>` }] }),
			);
			return model.pages[0]!.shapes.length;
		},
		expected: 1,
	},
];
