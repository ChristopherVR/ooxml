import { expect, test, type BrowserContext, type Page } from '@playwright/test';
import type { VisioEdit } from 'ooxml-core/visio';
import type { VisioViewerElement } from 'ooxml-ui/visio';
import { sampleSettled } from './demo-page';

// Two editors of one drawing group, move and undo at the same moment. Whatever wins, both show the
// same drawing, no shape is lost, and both can go on editing all of it.
const BOXES = ['901', '902'];
const CONNECTOR = '903';
const GROUP = '904';

async function openPair(context: BrowserContext, room: string) {
	const a = await context.newPage();
	const b = await context.newPage();
	await a.goto(`/demo/?embed=1&sample=1&share=${room}`);
	await sampleSettled(a);
	await b.goto(`/demo/?embed=1&share=${room}`);
	await expect(b.locator('visio-viewer svg.paper')).toContainText('Start with an idea');
	return { a, b };
}
/** Applies edits of the first page, with its id filled in. */
const edit = (page: Page, ...edits: Record<string, unknown>[]) =>
	page.locator('visio-viewer').evaluate((element: VisioViewerElement, list) => {
		const pageId = element.document!.pages[0]!.id;
		return element.applyEdits(list.map((item) => ({ ...item, pageId }) as unknown as VisioEdit));
	}, edits);
/** Where each of the shapes above is on the page, and the group it is in. */
const placed = (page: Page) =>
	page.locator('visio-viewer').evaluate(
		(element: VisioViewerElement, wanted) => {
			type Shape = VisioViewerElement['document'] extends infer D
				? NonNullable<D> extends { pages: readonly { shapes: readonly (infer S)[] }[] }
					? S
					: never
				: never;
			const out: Record<string, string> = {};
			const visit = (
				shape: Shape,
				parent: string,
				to: (x: number, y: number) => number[],
			): void => {
				const [a, b, c, d, e, f] = shape.transform;
				const own = (x: number, y: number) => to(a * x + c * y + e, b * x + d * y + f);
				if (wanted.includes(shape.id))
					out[shape.id] =
						`${parent} ${own(shape.width / 2, shape.height / 2).map((v) => v.toFixed(4))}`;
				for (const child of shape.children) visit(child as Shape, shape.id, own);
			};
			for (const shape of element.document!.pages[0]!.shapes) visit(shape, '', (x, y) => [x, y]);
			return out;
		},
		[...BOXES, CONNECTOR, GROUP],
	);
async function converged(a: Page, b: Page) {
	await expect
		.poll(async () => JSON.stringify(await placed(a)) === JSON.stringify(await placed(b)), {
			timeout: 30_000,
		})
		.toBe(true);
	const now = await placed(a);
	for (const id of [...BOXES, CONNECTOR]) expect(now[id], `shape ${id}`).toBeDefined();
	return now;
}

test('grouping, moving and undoing at once loses no shape and leaves all of them editable', async ({
	context,
}) => {
	const { a, b } = await openPair(context, `e2e-regroup-${Date.now().toString(36)}`);
	const box = { type: 'create-rectangle', width: 1, height: 1 };
	await edit(a, { ...box, shapeId: '901', x: 2, y: 2 }, { ...box, shapeId: '902', x: 5, y: 3 });
	await edit(a, {
		type: 'create-line',
		shapeId: CONNECTOR,
		beginX: 2,
		beginY: 2,
		endX: 5,
		endY: 3,
		connect: { begin: '901', end: '902' },
	});
	await expect.poll(async () => Object.keys(await placed(b)).length, { timeout: 30_000 }).toBe(3);

	// A groups the connected shapes while B moves one of them.
	await Promise.all([
		edit(a, { type: 'group-shapes', shapeId: GROUP, memberIds: [...BOXES, CONNECTOR] }),
		edit(b, { type: 'move-shape', shapeId: '901', x: 2, y: 6 }),
	]);
	await expect.poll(async () => (await placed(b))[GROUP], { timeout: 30_000 }).toBeDefined();
	await converged(a, b);

	// B can move the group, although its connector was changed by both.
	await edit(b, { type: 'move-shape', shapeId: GROUP, x: 5, y: 5 });
	await converged(a, b);

	// Undoing the grouping takes the shapes out for both and keeps where B put them.
	await a.locator('visio-viewer').evaluate((element: VisioViewerElement) => element.undo());
	await expect.poll(async () => (await placed(b))[GROUP], { timeout: 30_000 }).toBeUndefined();
	const apart = await converged(a, b);
	for (const id of BOXES) expect(apart[id]).toMatch(/^ /);

	for (const [page, id, x] of [
		[a, '901', 3],
		[b, '902', 7],
	] as const) {
		await edit(page, { type: 'move-shape', shapeId: id, x, y: 7 });
		await expect.poll(async () => (await placed(a))[id]).toBe(` ${x.toFixed(4)},7.0000`);
		await converged(a, b);
	}
});
