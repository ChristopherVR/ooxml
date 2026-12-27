import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import native from './__fixtures__/hidden-groups-native.json';
import { editVsdx, type VisioEdit } from './edit';
import type { VisioPage, VisioShape } from './model';
import { parseVsdx } from './parser';
import {
	visioAutoConnectPlan,
	visioFitToDrawingEdits,
	visioGroupCommand,
	visioMoveCommands,
	visioMovementShape,
	visioQuarterTurnCommand,
	visioSnapTargets,
	visioStyleFormattingShape,
	visioUngroupCommand,
} from './ui';
import { visioShows } from './visibility';

const source = new Uint8Array(
	readFileSync(new URL('./__fixtures__/hidden-groups-native.vsdx', import.meta.url)),
);
const first = async (bytes: Uint8Array = source) => (await parseVsdx(bytes)).pages[0]!;
const idOf = (page: VisioPage, name: string) => page.shapes.find((item) => item.nameU === name)!.id;
async function edited(edits: readonly VisioEdit[] | string | undefined): Promise<VisioPage> {
	if (!edits || typeof edits === 'string') throw new Error(edits ?? 'The command is refused.');
	return first((await editVsdx(source, edits)).bytes);
}

type Case = keyof typeof native;
interface Placed {
	name: string;
	parent?: string;
	pin: number[];
	angle?: number;
}
const rounded = (value: number) => Math.round(value * 1e4) / 1e4 + 0;
/** Every shape with its parent, pin and angle, sorted so that the page order does not matter. */
function placed(page: VisioPage, unnamed = ''): Placed[] {
	const result: Placed[] = [];
	const read = (shapes: readonly VisioShape[], parent?: string) => {
		for (const { nameU, rotation, children } of shapes) {
			const name = nameU ?? unnamed;
			result.push({
				name,
				...(parent === undefined ? {} : { parent }),
				pin: [rounded(rotation!.pinX), rounded(rotation!.pinY)],
				...(rounded(rotation!.angle) ? { angle: rounded(rotation!.angle) } : {}),
			});
			read(children, name);
		}
	};
	read(page.shapes);
	return result.sort((a, b) => a.name.localeCompare(b.name));
}
const recorded = (name: Case): Placed[] =>
	(native[name].shapes as Placed[])
		.map(({ name: shape, parent, pin, angle }) => ({
			name: shape,
			...(parent === undefined ? {} : { parent }),
			pin,
			...(angle ? { angle } : {}),
		}))
		.sort((a, b) => a.name.localeCompare(b.name));

it('moves, turns, groups and ungroups a hidden group with a member that shows, as Visio does', async () => {
	const page = await first();
	const group = idOf(page, 'group');
	expect(placed(page)).toEqual(recorded('source'));
	expect(placed(await edited(visioMoveCommands(page, [group], { x: 1, y: 0.5 })))).toEqual(
		recorded('move'),
	);
	expect(placed(await edited([visioQuarterTurnCommand(page, group, 'left')!]))).toEqual(
		recorded('rotate'),
	);
	const together = await edited([visioGroupCommand(page, [group, idOf(page, 'plain')])!]);
	expect(placed(together, 'outer')).toEqual(recorded('group'));
	expect(together.shapes.find((shape) => !shape.nameU)!.layerIds).toEqual([]);
	const apart = await edited([visioUngroupCommand(page, [group])!]);
	expect(placed(apart)).toEqual(recorded('ungroup'));
	const shown = (name: string) => !apart.shapes.find((shape) => shape.nameU === name)!.hidden;
	expect([shown('shows'), shown('hides')]).toEqual([true, false]);
});

it('fits the page to everything on it, hidden shapes included', async () => {
	const page = await first();
	const fitted = await edited(visioFitToDrawingEdits(page));
	// Visio leaves a quarter of an inch on each side, and half a line.
	const margin = 0.2552;
	const [width, height] = native.fit.page;
	expect(fitted.width).toBeCloseTo(width! - 2 * margin, 4);
	expect(fitted.height).toBeCloseTo(height! - 2 * margin, 4);
	const pins = (shapes: readonly Placed[], by: number) =>
		shapes
			.filter((shape) => !shape.parent)
			.map((shape) => [shape.name, ...shape.pin.map((value) => rounded(value - by))]);
	expect(pins(placed(fitted), 0)).toEqual(pins(recorded('fit'), margin));
});

it('connects to the group and snaps to it, and leaves alone what shows nothing', async () => {
	const page = await first();
	const [plain, group, nothing] = ['plain', 'group', 'hidden-plain'].map((name) =>
		idOf(page, name),
	) as [string, string, string];
	const glued = await edited(visioAutoConnectPlan(page, plain, 'left', { shapeId: group })?.edits);
	expect(glued.connectors.map((row) => row.toShapeId).sort()).toEqual([plain, group].sort());
	const snaps = visioSnapTargets(page, new Set([plain]), { shapes: true, guides: false });
	expect(snaps).toHaveLength(1);
	expect(snaps[0]).toMatchObject({ x: 1, width: 2, height: 1.5 });

	expect(visioShows(page.shapes.find((shape) => shape.id === nothing)!)).toBe(false);
	expect(visioMovementShape(page, nothing)).toBeUndefined();
	const shape = page.shapes.find((item) => item.id === group)!;
	// A group from a stencil is formatted whole, whether it shows itself or not.
	shape.masterId = '7';
	expect(visioStyleFormattingShape(page, group)).toBe(shape);
	delete shape.masterId;
	shape.children[0]!.hidden = true;
	expect(visioShows(shape)).toBe(false);
	expect(visioMovementShape(page, group)).toBeUndefined();
	expect(visioUngroupCommand(page, [group])).toBeUndefined();
});
