import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import type { VisioShape } from './model';
import { parseVsdx } from './parser';
import { cell, fixture, rectangle } from './test-fixtures';

const codes = ({ diagnostics }: { diagnostics: readonly { code: string }[] }) =>
	diagnostics.map(({ code }) => code);
const all = (shapes: readonly VisioShape[]): VisioShape[] =>
	shapes.flatMap((shape) => [shape, ...all(shape.children)]);

it('draws an instance of a master inside another instance of it', async () => {
	const file = new URL('./__fixtures__/nested-instances-native.vsdx', import.meta.url);
	const drawing = await parseVsdx(readFileSync(file));
	expect(codes(drawing)).not.toContain('master-inheritance-cycle');
	const shapes = all(drawing.pages[0]!.shapes);
	const [outer, ...inside] = ['Outer', 'Inner', 'Innermost'].map((name) =>
		shapes.find((shape) => shape.name === name)!,
	);
	for (const frame of [outer!, ...inside]) {
		const [box, title] = frame.children;
		expect(box!.geometry).toHaveLength(1);
		expect(box!.style.fill).toBe('#ddebf7');
		expect(title!.style.fill).toBe('#ffe699');
		expect(title!.text.plainText.trim()).toBe(frame.name === 'Innermost' ? 'Frame' : frame.name);
	}
});

it('stops at a master that contains itself', async () => {
	const nested = (master: string, id = '2') =>
		`<Shape ID="1" Type="Group">${rectangle}<Shapes><Shape ID="${id}" Type="Group" Master="${master}">${cell('PinX', 1)}</Shape></Shapes></Shape>`;
	const drawing = await parseVsdx(
		await fixture({
			masters: [
				{ id: '5', shapes: nested('6') },
				{ id: '6', shapes: nested('5') },
			],
			pages: [
				{
					id: '0',
					contents: `<Shapes><Shape ID="1" Type="Group" Master="5"><Shapes><Shape ID="2" Type="Group" MasterShape="2"/><Shape ID="3" Type="Group" Master="5"/></Shapes></Shape></Shapes>`,
				},
			],
		}),
	);
	expect(codes(drawing)).toContain('master-inheritance-cycle');
	expect(all(drawing.pages[0]!.shapes).length).toBeLessThan(20);
});
