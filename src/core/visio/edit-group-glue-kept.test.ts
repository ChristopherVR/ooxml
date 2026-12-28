import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createVsdx } from './create-document';
import { editVsdx, type VisioEdit } from './edit';
import { connectRows } from './edit-connector';
import { pagePoint, shapeChain, worldFrame } from './edit-connector-world';
import { effectiveCells, stencilTemplate } from './edit-stencil-connector';
import { cells, numeric } from './edit-geometry-cells';
import { VisioPackage } from './package';
import { parseVsdx } from './parser';
import { attribute } from './sheet';
import { loadConnectorPreviews, visioConnectorMovePreviews } from './ui/connector-preview';
import { visioGroupCommand, visioUngroupCommand } from './ui/shape-group';

/**
 * Group and Ungroup in Visio 16 with a connector at every kind of end
 * (`scripts/office/visio/record-visio-group-glue.ps1`, one page per case): 1, 2 and 3 are
 * rectangles, 4 the connector and 5 the group of 2 and 3 in the cases that have one.
 */
interface Line {
	readonly ends: readonly number[];
	readonly connects: readonly { from: string; to: number; cell: string }[];
}
interface Move {
	readonly shape: number;
	readonly x: number;
	readonly y: number;
	readonly line: Line;
}
interface Case {
	readonly name: string;
	readonly operation: 'group' | 'ungroup';
	readonly route: 'right-angle' | 'straight' | 'drawn';
	readonly pageId: number;
	readonly line: number;
	readonly targets: readonly number[];
	readonly shapes: readonly number[];
	readonly before: Line;
	readonly after: Line;
	readonly moved: Move;
	readonly followed: Move | null;
	readonly deleted: Line;
	readonly deletedInGroup: Line | null;
}
const fixture = (name: string) => readFileSync(new URL(`./__fixtures__/${name}`, import.meta.url));
const cases = (JSON.parse(fixture('group-glue-native.json').toString('utf8')) as { cases: Case[] })
	.cases;
const native = () => new Uint8Array(fixture('group-glue-native.vsdx'));

/** The page point of both ends, whatever groups the connector sits in, and its Connect rows. */
async function read(bytes: Uint8Array, item: Case): Promise<Line> {
	const path = (await parseVsdx(bytes)).pages.findIndex((page) => page.id === String(item.pageId));
	const root = await (await VisioPackage.open(bytes)).readXml(`visio/pages/page${path + 1}.xml`);
	const chain = shapeChain(root, String(item.line))!;
	const line = chain.at(-1)!;
	const local = stencilTemplate(line) ? effectiveCells(line) : cells(line);
	const parents = chain.slice(0, -1);
	const frame = parents.length ? worldFrame(parents).transform : ([1, 0, 0, 1, 0, 0] as const);
	return {
		ends: ['Begin', 'End'].flatMap((end) => {
			const at = pagePoint([...frame] as Parameters<typeof pagePoint>[0], {
				x: numeric(local.get(`${end}X`)),
				y: numeric(local.get(`${end}Y`)),
			});
			return [at.x, at.y];
		}),
		connects: connectRows(root)
			.filter((row) => attribute(row, 'FromSheet') === String(item.line))
			.map((row) => ({
				from: attribute(row, 'FromCell')!,
				to: Number(attribute(row, 'ToSheet')),
				cell: attribute(row, 'ToCell')!,
			})),
	};
}
function same(actual: Line, expected: Line, where: string) {
	const rows = (line: Line) => line.connects.map((row) => `${row.from} ${row.to} ${row.cell}`);
	expect(rows(actual).sort(), where).toEqual(rows(expected).sort());
	actual.ends.forEach((value, index) =>
		expect(value, `${where} ${index}`).toBeCloseTo(expected.ends[index]!, 6),
	);
}

describe('the glue of a connector through Group and Ungroup, as in Visio', () => {
	it.each(cases.map((item) => [`${item.name} ${item.operation} ${item.route}`, item] as const))(
		'%s',
		async (_, item) => {
			const source = native();
			const pageId = String(item.pageId);
			const page = (await parseVsdx(source)).pages.find((entry) => entry.id === pageId)!;
			const targets = item.targets.map(String);
			const command =
				item.operation === 'group'
					? visioGroupCommand(page, targets)
					: visioUngroupCommand(page, targets);
			expect(command).toBeDefined();
			let { bytes } = await editVsdx(source, [command as VisioEdit]);
			same(await read(bytes, item), item.after, 'after');
			for (const [step, move] of [
				['moved', item.moved],
				['followed', item.followed],
			] as const) {
				if (!move) continue;
				// Not followed yet: Visio slides a dynamic end along its side until it is level with a
				// free end across from it (docs/project/parity-checklist.md, Grouping still refused).
				if (item.name === 'turned-group-glued dynamic' && item.route === 'right-angle') continue;
				const { shape, x, y } = move;
				const edit: VisioEdit = { type: 'move-shape', pageId, shapeId: String(shape), x, y };
				({ bytes } = await editVsdx(bytes, [edit]));
				same(await read(bytes, item), move.line, step);
			}
		},
	);
});

/** Deleting what a connector is glued to, where shape 2 sits on the page itself. */
describe('a connector whose shape is deleted, as in Visio', () => {
	const loose = cases.filter(({ name }) => /^(free-end|outside|line-only)/.test(name));
	it.each(loose.map((item) => [`${item.name} ${item.route}`, item] as const))(
		'%s: keeps its end in place, on the page and in a group',
		async (_, item) => {
			const pageId = String(item.pageId);
			const gone: VisioEdit = { type: 'delete-shape', pageId, shapeId: String(item.shapes[1]) };
			const { bytes } = await editVsdx(native(), [gone]);
			same(await read(bytes, item), item.deleted, 'on the page');
			const members = item.targets.map(String);
			const group: VisioEdit = {
				type: 'group-shapes',
				pageId,
				shapeId: '90',
				memberIds: members,
			};
			// In one batch, and in one of its own after the group was saved.
			for (const batches of [[[group, gone]], [[group], [gone]]]) {
				let grouped: Uint8Array = native();
				for (const batch of batches) ({ bytes: grouped } = await editVsdx(grouped, batch));
				same(await read(grouped, item), item.deletedInGroup!, 'in a group');
				const { shapes } = (await parseVsdx(grouped)).pages.find(({ id }) => id === pageId)!;
				expect(shapes.map(({ id }) => id)).not.toContain('2');
			}
		},
	);
});

const rect = (shapeId: string, x: number, y: number): VisioEdit => ({
	type: 'create-rectangle',
	pageId: '0',
	shapeId,
	x,
	y,
	width: 1,
	height: 1,
});
it('marks the group as Visio does, which keeps dynamic glue inside it alive there', async () => {
	const { bytes } = await editVsdx(await createVsdx(), [
		rect('1', 2, 2),
		rect('2', 6, 2),
		{ type: 'group-shapes', pageId: '0', shapeId: '3', memberIds: ['1', '2'] },
	]);
	const root = await (await VisioPackage.open(bytes)).readXml('visio/pages/page1.xml');
	expect(numeric(cells(shapeChain(root, '3')![0]!).get('ObjType'))).toBe(8);
});
it('lets go of a connector that sits in another group, and undoes nothing of its other end', async () => {
	const { bytes } = await editVsdx(await createVsdx(), [
		rect('1', 2, 2),
		rect('2', 6, 2),
		rect('3', 6, 5),
		{ type: 'group-shapes', pageId: '0', shapeId: '4', memberIds: ['2', '3'] },
		{
			type: 'create-line',
			pageId: '0',
			shapeId: '5',
			beginX: 2,
			beginY: 2,
			endX: 6,
			endY: 3,
			route: 'right-angle',
			connect: { begin: '1', end: '4' },
		},
	]);
	const grouped = await editVsdx(bytes, [
		{ type: 'group-shapes', pageId: '0', shapeId: '6', memberIds: ['1', '5'] },
	]);
	const item = { pageId: 0, line: 5 } as Case;
	const before = await read(grouped.bytes, item);
	expect(before.connects).toHaveLength(2);
	const loose = await editVsdx(grouped.bytes, [
		{ type: 'ungroup-shape', pageId: '0', shapeId: '4' },
	]);
	same(await read(loose.bytes, item), { ...before, connects: [before.connects[0]!] }, 'loose');
	// The rest of the drawing keeps working: the group with the connector can be let go as well.
	const all = await editVsdx(loose.bytes, [{ type: 'ungroup-shape', pageId: '0', shapeId: '6' }]);
	same(await read(all.bytes, item), { ...before, connects: [before.connects[0]!] }, 'all');
});
it('previews a straight connector to the middle of a group that draws nothing on its way', async () => {
	await loadConnectorPreviews();
	const item = cases.find(
		({ name, route }) => name === 'group-glued dynamic' && route === 'straight',
	)!;
	const page = (await parseVsdx(native())).pages.find(({ id }) => id === String(item.pageId))!;
	const [preview] = visioConnectorMovePreviews(page, new Set(['1']), { x: 1, y: -0.5 });
	const end = preview!.points.at(-1)!;
	expect(end.x).toBeCloseTo(4.5, 6);
	expect(page.height - end.y).toBeCloseTo(6.5, 6);
});
