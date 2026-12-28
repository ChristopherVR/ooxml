import { expect, it } from 'vitest';
import { parseVsdx } from './parser';
import { fixture, shape } from './test-fixtures';

const cell = (name: string, value: number) => `<Cell N="${name}" V="${value}"/>`;

it('takes vertical text and compound lines from the styles of a shape', async () => {
	const { pages } = await parseVsdx(
		await fixture({
			document: `<StyleSheets><StyleSheet ID="0"/><StyleSheet ID="5" LineStyle="0" TextStyle="0">${cell('TextDirection', 1)}${cell('CompoundType', 1)}</StyleSheet></StyleSheets>`,
			pages: [
				{
					id: '0',
					contents: `<Shapes>${['LineStyle="5" TextStyle="5"', ''].map((styles, index) => shape(String(index + 1), `${cell('Width', 2)}${cell('Height', 1)}<Text>Down</Text>`, styles)).join('')}</Shapes>`,
				},
			],
		}),
	);
	const [styled, plain] = pages[0]!.shapes;
	expect(styled!.text.vertical).toBe(true);
	expect(plain!.text.vertical ?? false).toBe(false);
	expect(styled!.style.lineCompound).toBe(1);
	expect(plain!.style.lineCompound).toBeUndefined();
});
