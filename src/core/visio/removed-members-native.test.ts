import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import type { VisioShape } from './model';
import { parseVsdx } from './parser';
import { cell, fixture, shape } from './test-fixtures';

const names = ({ name, children }: VisioShape): string =>
	children.length ? `${name}(${children.map(names).join(' ')})` : name;

it('leaves out the members that were deleted from an instance, at every level', async () => {
	const file = new URL('./__fixtures__/removed-members-native.vsdx', import.meta.url);
	const { pages } = await parseVsdx(readFileSync(file));
	expect(pages[0]!.shapes.slice(1).map(names)).toEqual([
		'whole(panel handle window(frame glass))',
		'glass removed(panel handle window(frame))',
		'window removed(panel handle)',
	]);
});

it('keeps a shape added to an instance with the number of a member that was deleted', async () => {
	// After the glass was deleted from its window, the shape drawn there got its number.
	const file = new URL('./__fixtures__/removed-members-added-native.vsdx', import.meta.url);
	const [instance] = (await parseVsdx(readFileSync(file))).pages[0]!.shapes;
	expect(names(instance!)).toBe('A(panel knob window(frame own))');
	const own = instance!.children[2]!.children[1]!;
	expect(own.geometry).toHaveLength(1);
	expect(own.text.plainText).toBe('');
});

it('leaves out the members of a group that the instance does not name', async () => {
	const inner = shape('7', `<Shapes>${shape('8')}${shape('9')}</Shapes>`, 'Type="Group"');
	const master = shape('5', `<Shapes>${shape('6')}${inner}</Shapes>`, 'Type="Group"');
	const marks = '<Shape ID="4294967295" Del="1" MasterShape="9"/>';
	const named = shape('2', '', 'MasterShape="6"');
	const { pages } = await parseVsdx(
		await fixture({
			masters: [{ id: '1', shapes: master }],
			pages: [
				{
					id: '0',
					contents: `<Shapes>${shape('1', `<Shapes>${named}${marks}</Shapes>`, 'Master="1"')}</Shapes>`,
				},
			],
		}),
	);
	const [, group] = pages[0]!.shapes[0]!.children;
	expect(group!.children.map(({ id }) => id.split(':').at(-1))).toEqual(['8']);
});

it.each([
	['the number of a member', '2', 2],
	['another number', '9', 3],
])('takes a shape without a master shape and with %s for what it is', async (_, id, members) => {
	const master = shape(
		'5',
		`<Shapes>${shape('6', cell('Width', 14))}${shape('7')}</Shapes>`,
		'Type="Group"',
	);
	const list = shape(id, cell('Width', 3)) + shape('3', '', 'MasterShape="7"');
	const { pages } = await parseVsdx(
		await fixture({
			masters: [{ id: '1', shapes: master }],
			pages: [
				{
					id: '0',
					contents: `<Shapes>${shape('1', `<Shapes>${list}</Shapes>`, 'Master="1"')}</Shapes>`,
				},
			],
		}),
	);
	const { children } = pages[0]!.shapes[0]!;
	expect(children).toHaveLength(members);
	expect(children.some(({ width }) => width === 14)).toBe(members === 3);
});
