import type { GroupPptxElement, PptxElement } from '../../index';
import { describe, expect, it } from 'vitest';

import { groupElements, ungroupElements } from './group-ops';

/** A minimal shape in the coordinate space its container uses. */
function shape(id: string, x = 0, y = 0): PptxElement {
	return { type: 'shape', id, name: id, x, y, width: 10, height: 10 };
}

/** A group holding a nested group, as a real `p:grpSp` inside `p:grpSp` loads. */
function nestedGroup(id: string, innerId: string, leafId: string): GroupPptxElement {
	return {
		type: 'group',
		id,
		x: 100,
		y: 50,
		width: 200,
		height: 200,
		children: [
			{
				type: 'group',
				id: innerId,
				x: 5,
				y: 5,
				width: 50,
				height: 50,
				children: [shape(leafId, 1, 2)],
			},
			shape('leaf-b', 20, 30),
		],
	};
}

/** Every id in an element subtree, depth first. */
function collectIds(element: PptxElement): string[] {
	const ids = [element.id];
	if (element.type === 'group') {
		for (const child of element.children) {
			ids.push(...collectIds(child));
		}
	}
	return ids;
}

describe('ungroupElements: nested groups', () => {
	// Every binding renamed the top-level children only. Edits route by id
	// prefix (`master-` / `layout-` = template store), so a promoted nested
	// group carrying plain descendants had its inside edited into the slide
	// store and dropped on save.
	it('re-ids the descendants of a promoted nested group into the template store', () => {
		const group = nestedGroup('master-g', 'inner', 'leaf-a');
		const { elements, childIds } = ungroupElements([group], 'master-g', [
			'master-el-1',
			'master-el-2',
		]);

		expect(childIds).toStrictEqual(['master-el-1', 'master-el-2']);
		const promoted = elements[0];
		for (const id of collectIds(promoted)) {
			expect(id).toMatch(/^master-/);
		}
	});

	it('leaves descendant ids alone when they already route to the right store', () => {
		const group = nestedGroup('g', 'inner', 'leaf-a');
		const { elements } = ungroupElements([group], 'g', ['el-1', 'el-2']);

		// The promoted nested group takes the caller's id; ids animations and
		// collaborators still refer to, further down, are not churned.
		expect(collectIds(elements[0])).toStrictEqual(['el-1', 'leaf-a']);
	});

	it('deep-clones the promoted subtree so the original group is untouched', () => {
		const group = nestedGroup('g', 'inner', 'leaf-a');
		const { elements } = ungroupElements([group], 'g', ['el-1', 'el-2']);

		const promoted = elements[0] as GroupPptxElement;
		promoted.children[0].x = 999;
		promoted.children[0].id = 'renamed';

		const originalInner = group.children[0] as GroupPptxElement;
		expect(originalInner.children[0].x).toBe(1);
		expect(originalInner.children[0].id).toBe('leaf-a');
	});

	it('promotes children into slide-absolute coordinates', () => {
		const group = nestedGroup('g', 'inner', 'leaf-a');
		const { elements } = ungroupElements([group], 'g', ['el-1', 'el-2']);

		// inner sat at (5, 5) inside a group at (100, 50).
		expect(elements[0].x).toBe(105);
		expect(elements[0].y).toBe(55);
		// The leaf stays relative to the group it is still inside.
		expect((elements[0] as GroupPptxElement).children[0].x).toBe(1);
	});
});

describe('ungroupElements: a turned or flipped group', () => {
	const group = (over: Partial<GroupPptxElement>): GroupPptxElement => ({
		type: 'group',
		id: 'g',
		x: 100,
		y: 100,
		width: 200,
		height: 100,
		children: [{ ...shape('a', 0, 0), width: 40, height: 20, rotation: 30 } as PptxElement],
		...over,
	});
	const member = (over: Partial<GroupPptxElement>) =>
		ungroupElements([group(over)], 'g', []).elements[0];

	it('turns a member about the middle of the group', () => {
		// The middle of the member is 80 left of and 40 above that of the group, at (200, 150).
		const turned = member({ rotation: 90 });
		expect(turned.x + turned.width / 2).toBeCloseTo(240);
		expect(turned.y + turned.height / 2).toBeCloseTo(70);
		expect(turned.rotation).toBeCloseTo(120);
		expect(turned.flipHorizontal).toBe(false);
	});

	it('mirrors a member with its group', () => {
		const mirrored = member({ flipHorizontal: true });
		expect([mirrored.x, mirrored.y]).toEqual([260, 100]);
		expect(mirrored.rotation).toBeCloseTo(330);
		expect(mirrored.flipHorizontal).toBe(true);
		expect(mirrored.flipVertical).toBe(false);
	});

	it('turns the same way when the group is flipped both ways', () => {
		const both = member({ flipHorizontal: true, flipVertical: true, rotation: 10 });
		expect(both.rotation).toBeCloseTo(40);
		expect([both.flipHorizontal, both.flipVertical]).toEqual([true, true]);
	});

	it('leaves the turn and flips of members of a plain group alone', () => {
		const plain = member({});
		expect(plain.rotation).toBe(30);
		expect(plain).not.toHaveProperty('flipHorizontal');
	});
});

describe('grouping and the exact lengths of the file', () => {
	const EMU = 9525;
	/** A shape as loaded: whole pixels, and the lengths of the file beside them. */
	const loaded = (id: string, [x, y, width, height]: [number, number, number, number]) =>
		({
			type: 'shape',
			id,
			x: Math.round(x / EMU),
			y: Math.round(y / EMU),
			width: Math.round(width / EMU),
			height: Math.round(height / EMU),
			xEmu: x,
			yEmu: y,
			widthEmu: width,
			heightEmu: height,
		}) as PptxElement;

	it('does not move shapes by the part of a pixel that loading rounds off', () => {
		const shapes = [
			loaded('a', [1_000_000, 500_000, 400_000, 300_000]),
			loaded('b', [2_004_000, 900_000, 404_000, 300_000]),
		];
		const { elements } = groupElements(shapes, ['a', 'b'], 'g');
		const group = elements[0] as GroupPptxElement;
		expect(group.x * EMU).toBeCloseTo(1_000_000);
		expect(group.width * EMU).toBeCloseTo(1_408_000);
		expect(group.children[1].x * EMU).toBeCloseTo(1_004_000);

		const back = ungroupElements(elements, 'g', []).elements;
		expect(back.map((shape) => [shape.xEmu, shape.yEmu, shape.widthEmu])).toEqual([
			[1_000_000, 500_000, 400_000],
			[2_004_000, 900_000, 404_000],
		]);
	});

	it('hands the scale of the outer group to a group inside it', () => {
		// The outer group shows what it holds at twice the size.
		const inner = {
			...loaded('inner', [952_500, 0, 952_500, 952_500]),
			type: 'group',
			x: 200,
			y: 0,
			width: 200,
			height: 200,
			chOffXEmu: 0,
			chOffYEmu: 0,
			chExtWidthEmu: 952_500,
			chExtHeightEmu: 952_500,
			children: [{ ...loaded('leaf', [0, 0, 952_500, 952_500]), width: 200, height: 200 }],
		} as GroupPptxElement;
		const outer = {
			...loaded('outer', [952_500, 952_500, 3_810_000, 1_905_000]),
			type: 'group',
			chOffXEmu: 0,
			chOffYEmu: 0,
			chExtWidthEmu: 1_905_000,
			chExtHeightEmu: 952_500,
			children: [
				inner,
				{ ...loaded('turned', [0, 0, 952_500, 476_250]), width: 200, height: 100, rotation: 30 },
			],
		} as GroupPptxElement;
		const [promoted, turned] = ungroupElements([outer], 'outer', []).elements;
		expect(promoted).toMatchObject({
			x: 300,
			y: 100,
			width: 200,
			xEmu: 2_857_500,
			yEmu: 952_500,
			widthEmu: 1_905_000,
			heightEmu: 1_905_000,
			chExtWidthEmu: 952_500,
		});
		// Its size in the file is now the one it is seen with, so a save does not take it for resized.
		expect(turned).toMatchObject({ widthEmu: 1_905_000, heightEmu: 952_500, xEmu: 952_500 });
	});
});
