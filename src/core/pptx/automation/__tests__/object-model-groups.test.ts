import { describe, expect, it } from 'vitest';

import { PresentationSession, type RequestContext, type Shape } from '../object-model/index';
import { createTestPptxBytes } from './helpers/create-test-pptx';

const shapes = (context: RequestContext) => context.presentation.slides.getItemAt(0).shapes;

/** A deck whose first slide has two shapes and a text box on top of its own two, and their ids. */
async function withShapes() {
	const session = new PresentationSession(await createTestPptxBytes(2));
	const ids = await session.run(async (context) => {
		const added = [
			shapes(context).addGeometricShape('Rectangle', {
				left: 33.3,
				top: 20,
				width: 100,
				height: 50,
			}),
			shapes(context).addGeometricShape('Ellipse', { left: 200, top: 100, width: 80, height: 40 }),
			shapes(context).addTextBox('Note', { left: 300, top: 10, width: 50, height: 20 }),
		];
		added[1]!.tags.add('KIND', 'round');
		for (const shape of added) shape.load('id');
		await context.sync();
		return added.map(({ id }) => id);
	});
	return { session, ids: ids as [string, string, string] };
}
const PLACE = 'left, top, width, height';
const place = ({ left, top, width, height }: Shape) => [left, top, width, height];

describe('groups', () => {
	it('groups shapes given as objects and as ids', async () => {
		const { session, ids } = await withShapes();
		const groupId = await session.run(async (context) => {
			const group = shapes(context).addGroup([shapes(context).getItem(ids[0]), ids[1]]);
			group.load('id, type, name, level');
			await context.sync();
			expect([group.type, group.level]).toEqual(['Group', 0]);
			expect(group.name).toBe(`Group ${Number(group.id) - 1}`);
			return group.id;
		});
		// From the saved file, in the place of the lowest of the two.
		await session.run(async (context) => {
			const all = shapes(context).load('items/id');
			const group = shapes(context).getItem(groupId).load(PLACE);
			const inside = group.group.shapes;
			inside.load(`items/id, items/level, items/zOrderPosition, items/left, items/top`);
			const round = inside.getItem(ids[1]);
			const tag = round.tags.getItem('KIND').load('value');
			round.parentGroup.load('id');
			await context.sync();
			expect(all.items.map(({ id }) => id).slice(2)).toEqual([groupId, ids[2]]);
			expect(place(group)).toEqual([33.3, 20, 246.7, 120]);
			expect(inside.items.map((shape) => [shape.id, shape.level, shape.zOrderPosition])).toEqual([
				[ids[0], 1, 0],
				[ids[1], 1, 1],
			]);
			expect(inside.items.map((shape) => [shape.left, shape.top])).toEqual([
				[33.3, 20],
				[200, 100],
			]);
			expect(tag.value).toBe('round');
			expect(round.parentGroup.id).toBe(groupId);
		});
		expect(session.undo()).toBe(true);
		const count = await session.run(async (context) => {
			const result = shapes(context).getCount();
			await context.sync();
			return result.value;
		});
		expect(count).toBe(5);
	});

	it('keeps a shape object working when the shape goes into a group', async () => {
		const { session, ids } = await withShapes();
		await session.run(async (context) => {
			const held = shapes(context).getItem(ids[1]);
			const pair = shapes(context).addGroup([ids[0], held]);
			const outer = shapes(context).addGroup([pair, ids[2]]);
			held.left = 250;
			held.load(`level, ${PLACE}`);
			outer.load(PLACE);
			await context.sync();
			expect(held.level).toBe(2);
			expect(place(held)).toEqual([250, 100, 80, 40]);
			// The groups fit around what they hold.
			expect(place(outer)).toEqual([33.3, 10, 316.7, 130]);
		});
	});

	it('scales the shapes in a group with it, and leaves them there when it ends', async () => {
		const { session, ids } = await withShapes();
		await session.run(async (context) => {
			const inner = shapes(context).addGroup([ids[0], ids[1]]);
			const outer = shapes(context).addGroup([inner, ids[2]]).load('width');
			await context.sync();
			outer.width = outer.width * 2;
			await context.sync();
			const rectangle = outer.group.shapes.getItemAt(0).group.shapes.getItem(ids[0]).load(PLACE);
			await context.sync();
			expect(rectangle.left).toBeCloseTo(33.3);
			expect(rectangle.width).toBeCloseTo(200);
			outer.group.ungroup();
			inner.load('level');
			const wide = inner.group.shapes.getItem(ids[1]).load(PLACE);
			await context.sync();
			expect(inner.level).toBe(0);
			expect(wide.left).toBeCloseTo(33.3 + (200 - 33.3) * 2);
			expect(wide.width).toBeCloseTo(160);
			inner.group.ungroup();
			const free = shapes(context).getItem(ids[1]).load(`level, ${PLACE}`);
			await context.sync();
			expect([free.level, Math.round(free.left), Math.round(free.width)]).toEqual([0, 367, 160]);
		});
	});

	it('deletes shapes in a group, and the group with the last one', async () => {
		const { session, ids } = await withShapes();
		await session.run(async (context) => {
			const group = shapes(context).addGroup([ids[0], ids[1]]).load('id');
			group.group.shapes.getItem(ids[0]).delete();
			const left = group.group.shapes.getCount();
			await context.sync();
			expect(left.value).toBe(1);
			group.group.shapes.getItemAt(0).delete();
			const gone = shapes(context).getItemOrNullObject(group.id);
			await context.sync();
			expect(gone.isNullObject).toBe(true);
		});
	});

	it.each<[string, string, (context: RequestContext, ids: [string, string, string]) => void]>([
		['At least 2', 'InvalidArgument', (c, [a]) => shapes(c).addGroup([a, a])],
		['no shape with the id', 'ItemNotFound', (c, [a]) => shapes(c).addGroup([a, '999'])],
		['Expected an array', 'InvalidArgument', (c) => shapes(c).addGroup('all' as never)],
		[
			'another slide',
			'InvalidArgument',
			(c, [a]) => shapes(c).addGroup([a, c.presentation.slides.getItemAt(1).shapes.getItemAt(0)]),
		],
		['A table', 'InvalidArgument', (c, [a]) => shapes(c).addGroup([a, shapes(c).addTable(1, 1)])],
		[
			'in a group already',
			'InvalidArgument',
			(c, [a, b, d]) => {
				shapes(c).addGroup([a, b]);
				shapes(c).addGroup([shapes(c).getItem(d), a]);
			},
		],
		['not a group', 'GeneralException', (c, [a]) => shapes(c).getItem(a).group.ungroup()],
		['not in a group', 'GeneralException', (c, [a]) => shapes(c).getItem(a).parentGroup.delete()],
	])('refuses: %s', async (message, code, run) => {
		const { session, ids } = await withShapes();
		const before = session.bytes;
		const failed = session.run((context) => run(context, ids));
		await expect(failed).rejects.toMatchObject({ code, message: expect.stringContaining(message) });
		expect(session.bytes).toBe(before);
	});

	it('asks for a sync between resizing a group and using what it holds', async () => {
		const { session, ids } = await withShapes();
		await session.run(async (context) => {
			const group = shapes(context).addGroup([ids[0], ids[1]]);
			await context.sync();
			group.height = 200;
			group.group.shapes.getItemAt(0).left = 1;
			await expect(context.sync()).rejects.toMatchObject({ code: 'InvalidOperation' });
		});
	});
});
