import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { editVsdx, type VisioEdit } from './edit';
import { visioPointGlue } from './edit-connector-glue';
import { effectiveCells, effectiveRows, registerStencilShape } from './edit-stencil-connector';
import { instanceSheet, effectiveNode } from './edit-instance-sheet';
import { VisioPackage } from './package';
import { visioXml } from './parts';
import { attribute, children } from './sheet';
import { c, row } from './stencil-line-test-fixtures';
import { fixture, shape } from './test-fixtures';

type Value = number | [number, string];
interface State {
	cells: Record<string, Value>;
	paths: { type: number; cells: Value[] }[][];
}
interface Case {
	name: string;
	points: boolean;
	text: boolean;
	master: State;
	steps: { step: 'glued' | 'moved' | 'curved'; to?: [number, number]; state: State }[];
}
/** Recorded with scripts/office/visio/record-visio-routable-masters.ps1; see routable-masters-native.md. */
const { cases } = JSON.parse(
	readFileSync(new URL('./__fixtures__/routable-masters-native.json', import.meta.url), 'utf8'),
) as { cases: Case[] };
const TYPES: Record<number, string> = {
	138: 'MoveTo',
	139: 'LineTo',
	140: 'ArcTo',
	195: 'NURBSTo',
};
const AXES = ['X', 'Y', 'A', 'B', 'C', 'D', 'E'];
const value = (item: Value) => (typeof item === 'number' ? item : item[0]);
const cell = (name: string, item: Value) =>
	typeof item === 'number' ? c(name, item) : c(name, item[0], item[1]);
const paths = (state: State) =>
	state.paths
		.map(
			(rows, path) =>
				`<Section N="Geometry" IX="${path}">${rows.map(({ type, cells }, index) => row(index + 1, TYPES[type]!, cells.map((item, axis) => cell(AXES[axis]!, item)).join(''))).join('')}</Section>`,
		)
		.join('');
const sheet = (state: State) =>
	Object.entries(state.cells)
		.map(([name, item]) => cell(name, item))
		.join('');

const drawing = (item: Case) => {
	const first = item.steps[0]!.state;
	const glue = (end: 'Begin' | 'End') =>
		item.points
			? visioPointGlue(end === 'Begin' ? '1' : '2', end === 'Begin' ? 1 : 3)
			: `_WALKGLUE(${end === 'Begin' ? 'BegTrigger,EndTrigger' : 'EndTrigger,BegTrigger'},WalkPreference)`;
	const own: State = {
		...first,
		cells: Object.fromEntries(
			Object.entries(first.cells).map(([name, cached]): [string, Value] => {
				const end = /^(Begin|End)[XY]$/.exec(name)?.[1];
				if (end) return [name, [value(cached), glue(end as 'Begin' | 'End')]];
				const base = item.master.cells[name];
				// Visio saves a refreshed cache of the master's formula, but its own Width and Height.
				const same = Array.isArray(cached) && Array.isArray(base) && cached[1] === base[1];
				return [name, same && !/^(Width|Height)$/.test(name) ? [cached[0], 'Inh'] : cached];
			}),
		),
	};
	const box = (id: string, x: number, y: number) =>
		shape(
			id,
			c('PinX', x) +
				c('PinY', y) +
				c('Width', 1) +
				c('Height', 1) +
				c('LocPinX', 0.5, 'Width*0.5') +
				c('LocPinY', 0.5, 'Height*0.5') +
				// Visio's own drawings have it from their default style.
				c('EventXFMod', 0) +
				(item.points
					? `<Section N="Connection">${[
							[0.5, 0],
							[1, 0.5],
							[0.5, 1],
							[0, 0.5],
						]
							.map(([px, py], index) =>
								row(index, 'Connection', c('X', px!, `Width*${px}`) + c('Y', py!, `Height*${py}`)),
							)
							.join('')}</Section>`
					: '') +
				`<Section N="Geometry" IX="0">${[
					[0, 0],
					[1, 0],
					[1, 1],
					[0, 1],
					[0, 0],
				]
					.map(([px, py], index) =>
						row(
							index + 1,
							index ? 'LineTo' : 'MoveTo',
							c('X', px!, `Width*${px}`) + c('Y', py!, `Height*${py}`),
						),
					)
					.join('')}</Section>`,
			'Type="Shape"',
		);
	const connect = (end: 'Begin' | 'End') => {
		const [to, point] = end === 'Begin' ? ['1', 1] : ['2', 3];
		return `<Connect FromSheet="3" FromCell="${end}X" FromPart="${end === 'Begin' ? 9 : 12}" ToSheet="${to}" ${item.points ? `ToCell="Connections.X${point + 1}" ToPart="${100 + point}"` : 'ToCell="PinX" ToPart="3"'}/>`;
	};
	return fixture({
		masters: [
			{
				id: '4',
				shapes: shape(
					'5',
					sheet(item.master) + c('ObjType', 2) + paths(item.master),
					'Type="Shape"',
				),
			},
		],
		pages: [
			{
				id: '0',
				contents: `<Shapes>${box('1', 3, 5)}${box('2', 9, 3)}${shape(
					'3',
					sheet(own) +
						c('BegTrigger', 2, '_XFTRIGGER(Sheet.1!EventXFMod)') +
						c('EndTrigger', 2, '_XFTRIGGER(Sheet.2!EventXFMod)') +
						paths(own) +
						(item.text ? '<Text>ab</Text>' : ''),
					'Type="Shape" Master="4"',
				)}</Shapes><Connects>${connect('End')}${connect('Begin')}</Connects>`,
			},
		],
	});
};

/** What the connector draws, its master's cells and formulas considered. */
async function saved(bytes: Uint8Array) {
	const pkg = await VisioPackage.open(bytes);
	const page = (await visioXml(pkg, 'visio/pages/page1.xml', 'PageContents'))!;
	const master = (await visioXml(pkg, 'visio/masters/master1.xml', 'MasterContents'))!;
	const top = (root: Element) => children(children(root, 'Shapes')[0], 'Shape');
	const line = top(page).find((node) => attribute(node, 'ID') === '3')!;
	registerStencilShape(line, top(master)[0]!);
	const cells = effectiveCells(line);
	const drawn: number[][][] = [];
	for (const item of instanceSheet(line, top(master)[0]!).cells) {
		if (item.section?.name !== 'Geometry' || !item.row || !/^[XY]$/.test(item.name)) continue;
		const path = (drawn[Number(item.section.index ?? 0)] ??= []);
		const point = (path[Number(attribute(item.row, 'IX')) - 1] ??= []);
		point[item.name === 'X' ? 0 : 1] = Number(attribute(effectiveNode(item), 'V'));
	}
	return { cells, drawn, rows: effectiveRows(line, 'Geometry') };
}

const refused = (bytes: Uint8Array, edit: VisioEdit) =>
	editVsdx(bytes, [edit]).then(
		() => undefined,
		(error: { code?: string }) => error.code,
	);
const move = ([x, y]: readonly [number, number]): VisioEdit => ({
	type: 'move-shape',
	pageId: '0',
	shapeId: '2',
	x,
	y,
});
const curve: VisioEdit = {
	type: 'set-connector-route',
	pageId: '0',
	shapeId: '3',
	route: 'curved',
};

/** Visio keeps what these masters guard and draws the route turned or shifted, away from its ends. */
const GUARDED = ['turned box', 'pin from the begin'];

describe('connectors of routable masters with a drawing of their own', () => {
	for (const item of cases) {
		if (GUARDED.includes(item.name)) continue;
		it(`draws "${item.name}" as Visio 16 does`, async () => {
			let bytes = await drawing(item);
			for (const { step, to, state } of item.steps.slice(1)) {
				if (step === 'curved' && item.name === 'second path from the first') {
					// Visio cuts the second path off from the first there, which is not done here.
					expect(await refused(bytes, curve)).toBe('UNSUPPORTED_GEOMETRY_EDIT');
					return;
				}
				bytes = (await editVsdx(bytes, [step === 'curved' ? curve : move(to!)])).bytes;
				const { cells, drawn } = await saved(bytes);
				// Between fixed connection points Visio takes ways of its own (see the parity checklist):
				// what follows from the route is not compared there, the box and the other paths are.
				const routed = !item.points;
				for (const [name, expected] of Object.entries(state.cells)) {
					if (!routed && /^TxtPin/.test(name)) continue;
					expect(Number(attribute(cells.get(name), 'V')), `${step} ${to} ${name}`).toBeCloseTo(
						value(expected),
						/^TxtPin/.test(name) ? 2.7 : 5,
					);
				}
				expect(drawn.length, `${step} ${to}`).toBe(state.paths.length);
				for (const [path, rows] of state.paths.entries()) {
					if (!routed && path === 0) continue;
					expect(drawn[path]!.length, `${step} ${to} path ${path}`).toBe(rows.length);
					for (const [index, { cells: numbers }] of rows.entries())
						for (const axis of [0, 1])
							expect(
								drawn[path]![index]![axis],
								`${step} ${to} path ${path} row ${index}`,
							).toBeCloseTo(value(numbers[axis]!), 5);
				}
			}
		});
	}

	it.each(GUARDED)('refuses "%s" instead of drawing it away from its ends', async (name) => {
		const bytes = await drawing(cases.find((item) => item.name === name)!);
		expect(await refused(bytes, move([9, 9]))).toBe('UNSUPPORTED_GEOMETRY_EDIT');
	});

	it('leaves a blocked connector as it was when its second path cannot be computed', async () => {
		const item = cases.find(({ name }) => name === 'second path by formula')!;
		const odd = structuredClone(item);
		for (const state of [odd.master, ...odd.steps.map((step) => step.state)])
			state.paths[1]![0]!.cells[1] = [0.6, 'Height*RAND()'];
		expect(await refused(await drawing(odd), move([9, 9]))).toMatch(
			/^(UNSUPPORTED_GEOMETRY_EDIT|EDIT_UNSUPPORTED_DEPENDENCY)$/,
		);
	});

	it('refuses a master that draws thousands of further paths', async () => {
		const item = structuredClone(cases.find(({ name }) => name === 'second path by formula')!);
		const more = (count: number) => {
			const many = structuredClone(item);
			for (const state of [many.master, ...many.steps.map((step) => step.state)])
				state.paths.push(...Array.from({ length: count }, () => state.paths[1]!));
			return drawing(many);
		};
		expect(await refused(await more(20), curve)).toBeUndefined();
		expect(await refused(await more(2000), curve)).toBe('UNSUPPORTED_GEOMETRY_EDIT');
	});
});
