import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { editVsdx, type VisioEdit } from './edit';
import { effectiveNode, instanceSheet } from './edit-instance-sheet';
import { effectiveCells, registerStencilShapes, stencilTemplate } from './edit-stencil-connector';
import { masterTemplate } from './edit-text-scope';
import { VisioPackage } from './package';
import { parseVsdx } from './parser';
import { indexedPart, related, visioXml } from './parts';
import { attribute, children } from './sheet';

type Do = [number, number] | 'curved' | 'straight';
interface Case {
	name: string;
	/** ObjType: 2 for a master that Visio routes, 0 for a plain line. */
	type: number;
	/** The shape that moves, and the connector. */
	ids: [number, number];
	steps: { do: Do; state: { cells: Record<string, number>; paths: [number, number][][] } }[];
}
/** Recorded with scripts/office/visio/record-visio-line-masters.ps1; see line-masters-native.md. */
const fixture = (name: string) => readFileSync(new URL(`./__fixtures__/${name}`, import.meta.url));
const { cases } = JSON.parse(fixture('line-masters-native.json').toString('utf8')) as {
	cases: Case[];
};
const source = new Uint8Array(fixture('line-masters-native.vsdx'));

/** What the connector holds and draws, its master's cells and formulas considered. */
async function saved(bytes: Uint8Array, pageId: string, id: number) {
	const pkg = await VisioPackage.open(bytes);
	const documentPart = (await related(pkg, '', 'document'))!;
	const pagesPart = (await related(pkg, documentPart, 'pages'))!;
	const entry = children(await visioXml(pkg, pagesPart, 'Pages'), 'Page').find(
		(page) => attribute(page, 'ID') === pageId,
	)!;
	const part = await indexedPart(pkg, pagesPart, entry, 'page');
	const root = await visioXml(pkg, part, 'PageContents');
	await registerStencilShapes(new Map([[pageId, root]]), masterTemplate(pkg), () => {});
	const line = children(children(root, 'Shapes')[0], 'Shape').find(
		(shape) => attribute(shape, 'ID') === String(id),
	)!;
	const drawn: number[][][] = [];
	for (const item of instanceSheet(line, stencilTemplate(line)!).cells) {
		if (item.section?.name !== 'Geometry' || !item.row || !/^[XY]$/.test(item.name)) continue;
		const path = (drawn[Number(item.section.index ?? 0)] ??= []);
		const point = (path[Number(attribute(item.row, 'IX')) - 1] ??= []);
		point[item.name === 'X' ? 0 : 1] = Number(attribute(effectiveNode(item), 'V'));
	}
	return { cells: effectiveCells(line), drawn };
}

describe('connectors of masters that are not built like the Dynamic connector', () => {
	it.each(cases)('draws them as Visio 16 does: $name', async ({ name, type, ids, steps }) => {
		const pageId = (await parseVsdx(source)).pages.find((page) => page.name === name)!.id;
		const connector = String(ids[1]);
		let bytes: Uint8Array = source;
		for (const { do: step, state } of steps) {
			const edit: VisioEdit =
				typeof step === 'string'
					? { type: 'set-connector-route', pageId, shapeId: connector, route: step }
					: { type: 'move-shape', pageId, shapeId: String(ids[0]), x: step[0], y: step[1] };
			bytes = (await editVsdx(bytes, [edit])).bytes;
			const { cells, drawn } = await saved(bytes, pageId, ids[1]);
			for (const [cell, expected] of Object.entries(state.cells))
				expect(Number(attribute(cells.get(cell), 'V') ?? 0), `${step} ${cell}`).toBeCloseTo(
					expected,
					// Visio places a label along a curve by steps.
					/^TxtPin/.test(cell) ? 2.5 : 5,
				);
			expect(drawn, String(step)).toEqual(
				state.paths.map((rows) =>
					rows.map((point) => point.map((at) => expect.closeTo(at, type === 2 ? 5 : 4))),
				),
			);
		}
	});
});
