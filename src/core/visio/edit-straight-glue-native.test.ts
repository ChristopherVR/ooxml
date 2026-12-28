import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { editVsdx, type VisioEdit } from './edit';
import type { VisioDocument } from './model';
import { parseVsdx } from './parser';
import { loadConnectorPreviews, visioConnectorMovePreviews } from './ui/connector-preview';

/**
 * Where Visio 16 ends a straight connector glued to a whole shape or group
 * (`scripts/office/visio/record-visio-straight-glue.ps1`), one page per kind of target. The shape
 * at the begin of the connector, or its free begin, moves to each place in turn.
 */
interface Case {
	readonly name: string;
	readonly pageId: number;
	readonly line: number;
	/** The shape the begin is glued to, or 0. */
	readonly begin: number;
	readonly target: number;
	/** BeginX, BeginY, EndX and EndY for each place. */
	readonly ends: readonly (readonly number[])[];
}
const fixture = (name: string) => readFileSync(new URL(`./__fixtures__/${name}`, import.meta.url));
const { places, cases } = JSON.parse(fixture('straight-glue-native.json').toString('utf8')) as {
	places: readonly (readonly [number, number])[];
	cases: readonly Case[];
};
const native = new Uint8Array(fixture('straight-glue-native.vsdx'));
const page = (document: VisioDocument, item: Case) =>
	document.pages.find(({ id }) => id === String(item.pageId))!;
const near = (actual: readonly number[], expected: readonly number[], where: string) =>
	expected.forEach((value, index) =>
		// Splines are drawn here from pieces that stay within a ten thousandth of an inch.
		expect(
			Math.abs(actual[index]! - value),
			`${where}: ${index} ${actual} for ${expected}`,
		).toBeLessThan(2e-4),
	);

describe('a straight connector ends on what its shape draws, as in Visio', () => {
	it.each(places.map(([x, y], index) => [x, y, index] as const))(
		'with its begin at %s, %s',
		async (x, y, index) => {
			const edits = cases.map((item): VisioEdit => {
				const at = { pageId: String(item.pageId), x, y };
				return item.begin
					? { type: 'move-shape', shapeId: String(item.begin), ...at }
					: { type: 'move-line-endpoint', shapeId: String(item.line), endpoint: 'begin', ...at };
			});
			await loadConnectorPreviews();
			const source = await parseVsdx(native);
			const moved = await parseVsdx((await editVsdx(native, edits)).bytes);
			for (const item of cases) {
				const expected = item.ends[index]!;
				const line = page(moved, item).shapes.find(({ id }) => id === String(item.line))!;
				const [a, b, c, d, e, f] = line.transform;
				const saved = [line.lineEnds!.begin, line.lineEnds!.end].flatMap((end) => [
					a * end.x + c * end.y + e,
					b * end.x + d * end.y + f,
				]);
				near(saved, expected, `${item.name}, saved`);
				// A shape in a group is not looked up while its connector is dragged.
				if (!item.begin || item.name === 'glued to a member') continue;
				// The line shown while the shape is dragged is the one that is saved.
				const shown = page(source, item);
				const id = String(item.begin);
				const from = shown.shapes.find((shape) => shape.id === id)!;
				const [preview] = visioConnectorMovePreviews(shown, new Set([id]), {
					x: x - from.transform[4] - from.width / 2,
					y: y - from.transform[5] - from.height / 2,
				});
				near(
					preview!.points.flatMap((point) => [point.x, shown.height - point.y]),
					expected,
					`${item.name}, shown`,
				);
			}
		},
	);
});
