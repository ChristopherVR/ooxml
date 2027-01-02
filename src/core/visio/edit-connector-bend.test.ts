import { readFileSync } from 'node:fs';
import { describe, expect, it, vi } from 'vitest';
import { copyBends, heldBends } from './edit-connector-bend-hold';
import { editVsdx, type VisioEdit } from './edit';
import { registerStencilShapes } from './edit-stencil-connector';
import { masterTemplate } from './edit-text-scope';
import type { VisioPage, VisioShape } from './model';
import { VisioPackage } from './package';
import { fail } from './package-common';
import { parseVsdx } from './parser';
import { visioXml } from './parts';
import { visioConnectorMovePreviews } from './ui/connector-preview';

type Point = [number, number];
type Single = ['move' | 'size' | 'end' | 'line' | 'glue', string, number, number];
/** The shapes named, moved by a distance: as a selection, in a group, or in one and `z` with it. */
type Several = ['together' | 'group' | 'with z', string, number, number];
type Step = Single | Several;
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
const edits = (item: Case, pageId: string, [what, which, x, y]: Single): VisioEdit[] => {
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
const isSingle = (step: Step): step is Single => !['together', 'group', 'with z'].includes(step[0]);
const GROUP = '90';
/** The transactions of a step: grouping is one of its own unless `joined`. */
const several = (
	item: Case,
	page: VisioPage,
	[what, which, x, y]: Several,
	joined = false,
): VisioEdit[][] => {
	const pageId = page.id;
	const named = which.split(' ').map((name) => String(item.ids[name as 'a']));
	const move = (shapeId: string, over: readonly string[]): VisioEdit => {
		const boxes = page.shapes.filter((shape) => over.includes(shape.id));
		const middle = (at: 4 | 5, size: 'width' | 'height') =>
			(Math.min(...boxes.map((shape) => shape.transform[at])) +
				Math.max(...boxes.map((shape) => shape.transform[at] + shape[size]))) /
			2;
		const [px, py] = [middle(4, 'width'), middle(5, 'height')];
		return { type: 'move-shape', pageId, shapeId, x: px + x, y: py + y };
	};
	if (what === 'together') return [named.map((id) => move(id, [id]))];
	const made = page.shapes.some((shape) => shape.id === GROUP);
	const group: VisioEdit[] = made
		? []
		: [{ type: 'group-shapes', pageId, shapeId: GROUP, memberIds: named }];
	const z = String(item.ids.z);
	const moves = [move(GROUP, made ? [GROUP] : named), ...(what === 'with z' ? [move(z, [z])] : [])];
	return joined || made ? [[...group, ...moves]] : [group, moves];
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

/** Recorded, but not done here. */
const REFUSED = /^(an oval |one shape follows)/;

describe('a straight connector that was bent by hand', () => {
	it.each(cases.filter(({ name }) => !REFUSED.test(name)))(
		'follows its ends as in Visio: $name',
		async (item) => {
			const { id } = await pageOf(source, item.name);
			let bytes: Uint8Array = source;
			for (const { do: step, state } of item.steps) {
				const steps = isSingle(step)
					? [edits(item, id, step)]
					: several(item, await pageOf(bytes, item.name), step);
				for (const edit of steps) bytes = (await editVsdx(bytes, edit)).bytes;
				const page = await pageOf(bytes, item.name);
				const shape = page.shapes.find((one) => one.id === String(item.ids.c))!;
				expect(drawn(shape), step.join(' ')).toEqual(close(state.path));
				expect(await code(bytes, item.name, item.ids.c), step.join(' ')).toBe(state.code);
			}
		},
	);

	it('keeps the bends through several edits of one save', async () => {
		const item = cases[0]!;
		const { id } = await pageOf(source, item.name);
		const all = item.steps.flatMap((step) => edits(item, id, step.do as Single));
		const page = await pageOf((await editVsdx(source, all)).bytes, item.name);
		const shape = page.shapes.find((one) => one.id === String(item.ids.c))!;
		expect(drawn(shape)).toEqual(close(item.steps.at(-1)!.state.path));
	});

	it('takes the bends along when one save groups a shape and moves both, in any order', async () => {
		const item = cases.find(({ name }) => name === 'a group and the other shape, never again')!;
		const page = await pageOf(source, item.name);
		const [first] = item.steps;
		const [all] = several(item, page, first!.do as Several, true);
		const [group, moveGroup, moveOther] = all!;
		for (const order of [all!, [group!, moveOther!, moveGroup!]]) {
			const after = await pageOf((await editVsdx(source, order)).bytes, item.name);
			const shape = after.shapes.find((one) => one.id === String(item.ids.c))!;
			expect(drawn(shape)).toEqual(close(first!.state.path));
		}
	});

	it('takes the moves of both its shapes by different ways one after the other', async () => {
		const item = cases[0]!;
		const { id } = await pageOf(source, item.name);
		const { bytes } = await editVsdx(source, [
			...edits(item, id, ['move', 'a', 3, 7.5]),
			...edits(item, id, ['move', 'z', 6.1, 6.5]),
		]);
		const shape = (await pageOf(bytes, item.name)).shapes.find(
			(one) => one.id === String(item.ids.c),
		)!;
		expect(drawn(shape)).toEqual(
			close([
				[3.5, 7.5],
				[4.4, 6.5],
				[5.6, 6.5],
			]),
		);
	});

	it('reads a page once for all its bent connectors, and stops at the deadline', async () => {
		const { default: JSZip } = await import('jszip');
		const part = 'visio/pages/page1.xml';
		const work = async (copies: number) => {
			const zip = await JSZip.loadAsync(source);
			const xml = await zip.file(part)!.async('string');
			const repeat = (body: string) =>
				Array.from({ length: copies }, (_, copy) =>
					body
						.replace(
							/\b(ID|FromSheet|ToSheet)='(\d+)'/g,
							(_all, name, id) => `${name}='${Number(id) + 100 * copy}'`,
						)
						.replace(/Sheet\.(\d+)!/g, (_all, id) => `Sheet.${Number(id) + 100 * copy}!`),
				).join('');
			zip.file(
				part,
				xml.replace(/(?<=<(Shapes|Connects)>).*(?=<\/\1>)/gs, (body) => repeat(body)),
			);
			const pkg = await VisioPackage.openReadOnly(await zip.generateAsync({ type: 'uint8array' }));
			const root = await visioXml(pkg, part, 'PageContents');
			await registerStencilShapes(new Map([['0', root]]), masterTemplate(pkg), () => {});
			const reads = vi.spyOn(Object.getPrototypeOf(root), 'getAttribute');
			try {
				copyBends(root, root, () => {});
				const shapes = Array.from(root.getElementsByTagName('Shape'));
				expect(shapes.filter((shape) => heldBends(shape)?.ends.begin)).toHaveLength(copies);
				expect(() => copyBends(root, root, () => fail('LIMIT_RUNTIME', 'Too long.'))).toThrow(
					'Too long.',
				);
				return reads.mock.calls.length;
			} finally {
				reads.mockRestore();
			}
		};
		expect((await work(80)) / (await work(20))).toBeLessThan(5);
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
		// Visio straightens most lines whose bend comes to lie in the box of an oval, but not all.
		for (const name of ['an oval over a bend', 'an oval beside a bend']) {
			const over = await refused(name, (item, pageId) =>
				edits(item, pageId, item.steps[0]!.do as Single),
			);
			expect(over?.message, name).toMatch(/run through a shape/);
		}
		// A shape that a formula places by the other glued one is not recalculated here yet.
		const follows = await refused('one shape follows the other', (item, pageId) =>
			edits(item, pageId, item.steps[0]!.do as Single),
		);
		expect(follows?.message).toMatch(/formula/);
		const turned = await refused('whole shapes', (item, pageId) => [
			{ type: 'rotate-shape', pageId, shapeId: String(item.ids.z), angle: Math.PI / 6 },
		]);
		expect(turned?.message).toMatch(/turned/);
	});

	it('refuses to move both shapes when the formula of the second says where it goes', async () => {
		const { default: JSZip } = await import('jszip');
		const item = cases[0]!;
		const { id } = await pageOf(source, item.name);
		const both = async (formula: string) => {
			const zip = await JSZip.loadAsync(source);
			for (const file of zip.file(/pages\/page\d+\.xml$/)) {
				const pin = new RegExp(`(<Shape ID='${item.ids.z}'.*?<Cell N='PinX' V='5.5')(?=/>)`, 's');
				zip.file(file.name, (await file.async('string')).replace(pin, `$1 F='${formula}'`));
			}
			const bytes = await zip.generateAsync({ type: 'uint8array' });
			const moves = [
				...edits(item, id, ['move', 'a', 3, 7.5]),
				...edits(item, id, ['move', 'z', 6, 6.5]),
			];
			const page = await pageOf((await editVsdx(bytes, moves)).bytes, item.name);
			return drawn(page.shapes.find((one) => one.id === String(item.ids.c))!);
		};
		expect(await both('2.75*2')).toEqual(
			close([
				[3.5, 7.5],
				[4.9, 7.5],
				[5.5, 6.5],
			]),
		);
		await expect(both('GUARD(5.5)')).rejects.toThrow(/a formula places a shape/);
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
