import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { editVsdx, type VisioEdit } from './edit';
import type { VisioShape } from './model';
import { parseVsdx } from './parser';
import { visioConnectorMovePreviews } from './ui/connector-preview';

type Point = [number, number];
type Step = ['move' | 'size' | 'end' | 'line' | 'glue', string, number, number];
interface State {
	path: Point[];
	code: number;
	label: Point;
}
interface Case {
	name: string;
	ids: Record<'a' | 'z' | 't' | 'c', number>;
	start: State;
	steps: { do: Step; state: State }[];
}
/** Recorded with scripts/office/visio/record-visio-bent-straight-moves.ps1; see bent-straight-moves-native.md. */
const fixture = (name: string) => readFileSync(new URL(`./__fixtures__/${name}`, import.meta.url));
const { cases } = JSON.parse(fixture('bent-straight-moves-native.json').toString('utf8')) as {
	cases: Case[];
};
const source = new Uint8Array(fixture('bent-straight-moves-native.vsdx'));

const unedited = parseVsdx(source);
const pageOf = async (bytes: Uint8Array, name: string) =>
	(await (bytes === source ? unedited : parseVsdx(bytes))).pages.find(
		(page) => page.name === name,
	)!;
const drawn = (shape: VisioShape): Point[] => {
	const [a, b, c, d, e, f] = shape.transform;
	return [...shape.geometry[0]!.path.matchAll(/[ML] (\S+) (\S+)/g)].map(([, x, y]) => [
		a * Number(x) + c * Number(y) + e,
		b * Number(x) + d * Number(y) + f,
	]);
};
const edits = (item: Case, pageId: string, [what, which, x, y]: Step): VisioEdit[] => {
	const shapeId = String(item.ids[which as 'a']);
	const connector = String(item.ids.c);
	const move = (id: string): VisioEdit => ({ type: 'move-shape', pageId, shapeId: id, x, y });
	switch (what) {
		case 'move':
			return [move(shapeId)];
		case 'line':
			return [move(connector)];
		case 'size':
			return [{ type: 'resize-shape', pageId, shapeId, width: x, height: y }];
		case 'end':
			return [
				{
					type: 'move-line-endpoint',
					pageId,
					shapeId: connector,
					endpoint: which as 'begin' | 'end',
					x,
					y,
				},
			];
		case 'glue':
			return [
				move(shapeId),
				{ type: 'glue-connector', pageId, shapeId: connector, endpoint: 'end', target: shapeId },
			];
	}
};
const close = (points: readonly Point[]) =>
	points.map(([x, y]) => [expect.closeTo(x, 4), expect.closeTo(y, 4)]);
const code = async (bytes: Uint8Array, name: string, id: number) => {
	const { default: JSZip } = await import('jszip');
	const zip = await JSZip.loadAsync(bytes);
	const pages = await zip.file('visio/pages/pages.xml')!.async('string');
	const rels = await zip.file('visio/pages/_rels/pages.xml.rels')!.async('string');
	const page = pages.split('<Page ').find((text) => text.includes(`Name='${name}'`))!;
	const rel = /<Rel r:id=['"](\w+)['"]/.exec(page)![1]!;
	const target = new RegExp(`<Relationship [^>]*Id=['"]${rel}['"][^>]*>`).exec(rels)![0];
	const part = /Target=['"]([^'"]+)['"]/.exec(target)![1]!;
	const text = await zip.file(`visio/pages/${part}`)!.async('string');
	const shape = text.slice(text.search(new RegExp(`<Shape ID=['"]${id}['"]`)));
	return Number(/<Cell N=['"]ConFixedCode['"] V=['"](\d)['"]/.exec(shape)?.[1] ?? 0);
};

describe('a straight connector that was bent by hand', () => {
	it.each(cases)('follows its ends as in Visio: $name', async (item) => {
		const { id } = await pageOf(source, item.name);
		let bytes: Uint8Array = source;
		for (const { do: step, state } of item.steps) {
			bytes = (await editVsdx(bytes, edits(item, id, step))).bytes;
			const page = await pageOf(bytes, item.name);
			const shape = page.shapes.find((one) => one.id === String(item.ids.c))!;
			expect(drawn(shape), step.join(' ')).toEqual(close(state.path));
			expect(await code(bytes, item.name, item.ids.c), step.join(' ')).toBe(state.code);
		}
	});

	it('keeps the bends through several edits of one save', async () => {
		const item = cases[0]!;
		const { id } = await pageOf(source, item.name);
		const all = item.steps.flatMap((step) => edits(item, id, step.do));
		const page = await pageOf((await editVsdx(source, all)).bytes, item.name);
		const shape = page.shapes.find((one) => one.id === String(item.ids.c))!;
		expect(drawn(shape)).toEqual(close(item.steps.at(-1)!.state.path));
	});

	it('takes the bends along when both its shapes move together', async () => {
		// Selection.Move of both shapes by (0.5, 1.5) in Visio: (3.5, 8), (4.9, 8), (5.5, 7).
		for (const name of ['whole shapes', 'connection points']) {
			const item = cases.find((one) => one.name === name)!;
			const before = await pageOf(source, name);
			const move = (which: 'a' | 'z', x: number, y: number) =>
				edits(item, before.id, ['move', which, x, y]);
			const { bytes } = await editVsdx(source, [
				...move('a', 2.5 + 0.5, 6.5 + 1.5),
				...move('z', 5.5 + 0.5, 5.5 + 1.5),
			]);
			const shape = (await pageOf(bytes, name)).shapes.find(
				(one) => one.id === String(item.ids.c),
			)!;
			expect(drawn(shape), name).toEqual(
				close([
					[3.5, 8],
					[4.9, 8],
					[5.5, 7],
				]),
			);
		}
	});

	it('shows the bends while a shape is dragged', async () => {
		const item = cases[0]!;
		const page = await pageOf(source, item.name);
		const preview = (ids: number[]) =>
			visioConnectorMovePreviews(page, new Set(ids.map(String)), { x: 1, y: 0 })[0]!.points.map(
				({ x, y }): Point => [x, page.height - y],
			);
		expect(preview([item.ids.z])).toEqual(close(item.steps[0]!.state.path));
		expect(preview([item.ids.a, item.ids.z])).toEqual(
			close(item.start.path.map(([x, y]): Point => [x + 1, y])),
		);
	});

	const refused = async (name: string, edit: (item: Case, pageId: string) => VisioEdit[]) => {
		const item = cases.find((one) => one.name === name)!;
		const { id } = await pageOf(source, name);
		return editVsdx(source, edit(item, id)).then(
			() => undefined,
			(error: { code?: string; message: string }) => error,
		);
	};
	it('refuses what Visio decides in a way that is not known', async () => {
		// The run from the other end goes through the shape that is glued now.
		const across = await refused('glued to a box', (item, pageId) =>
			edits(item, pageId, ['glue', 't', 3.75, 6.5]),
		);
		expect(across?.code).toBe('UNSUPPORTED_GEOMETRY_EDIT');
		expect(across?.message).toMatch(/bent by hand.*another route first/);
		const turned = await refused('whole shapes', (item, pageId) => [
			{ type: 'rotate-shape', pageId, shapeId: String(item.ids.z), angle: Math.PI / 6 },
		]);
		expect(turned?.message).toMatch(/turned/);
	});

	it('loses its bends with another route, and can then be moved anywhere', async () => {
		const item = cases[0]!;
		const { id } = await pageOf(source, item.name);
		const shapeId = String(item.ids.c);
		const { bytes } = await editVsdx(source, [
			{ type: 'set-connector-route', pageId: id, shapeId, route: 'right-angle' },
			{ type: 'set-connector-route', pageId: id, shapeId, route: 'straight' },
			{ type: 'move-shape', pageId: id, shapeId: String(item.ids.a), x: 4.75, y: 5.9 },
		]);
		const page = await pageOf(bytes, item.name);
		expect(drawn(page.shapes.find((one) => one.id === shapeId)!)).toHaveLength(2);
	});

	it('takes a saved line jump for no bend', async () => {
		const { default: JSZip } = await import('jszip');
		const part = 'visio/pages/page1.xml';
		/** The bent connector of the line jump recording, which Visio may not lay out again. */
		const moved = async (change: (xml: string) => string) => {
			const zip = await JSZip.loadAsync(fixture('bent-straight-jumps-native.vsdx'));
			const xml = await zip.file(part)!.async('string');
			const fixed = xml.replace(/(<Shape ID='1'[^>]*>)/, "$1<Cell N='ConFixedCode' V='3'/>");
			zip.file(part, change(fixed));
			const bytes = await zip.generateAsync({ type: 'uint8array' });
			const edit = { pageId: '0', shapeId: '1', endpoint: 'end', x: 5.3, y: 7.2 } as const;
			const result = await editVsdx(bytes, [{ type: 'move-line-endpoint', ...edit }]);
			const page = (await parseVsdx(result.bytes)).pages[0]!;
			return drawn(page.shapes.find((shape) => shape.id === '1')!);
		};
		expect(await moved((xml) => xml)).toEqual(
			close([
				[1, 2],
				[4.5, 2.5],
				[5.3, 7.2],
			]),
		);
		// With corners instead of an arc it looks as bends do.
		await expect(
			moved((xml) =>
				xml.replace(
					/<Row T='ArcTo' IX='3'>(.*?)<Cell N='A'[^>]*>(<\/Row><Row T='LineTo') IX='4'(.*?) IX='5'/s,
					"<Row T='LineTo' IX='3'><Cell N='X' V='1.49'/><Cell N='Y' V='0.3'/></Row>" +
						"<Row T='LineTo' IX='4'>$1$2 IX='5'$3 IX='6'",
				),
			),
		).rejects.toThrow(/line jump/);
	});
});
