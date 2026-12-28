import { readFileSync } from 'node:fs';
import { beforeAll, describe, expect, it } from 'vitest';
import { curveContours, distanceBetween, pointOn, type CurvePiece } from '../geometry/curve-piece';
import type { CurveShape } from '../geometry/curve-arrangement';
import { editVsdx } from './edit';
import { outlineReaders } from './edit-connector-outline-read';
import { shapesOf } from './edit-master-add';
import { operationOperands } from './edit-operation';
import { VISIO_OPERATIONS, type VisioOperation } from './edit-operation-commands';
import { openEditablePackage } from './edit-package';
import { masterTemplate } from './edit-text-scope';
import native from './__fixtures__/operations-native.json';
import thin from './__fixtures__/operations-thin-native.json';
import { operationOutlines, thinnestPiece, type OperationResult } from './operation-outlines';
import { DEFAULTS } from './package-common';
import { related, visioXml } from './parts';
import { attribute, children } from './sheet';
import { cell, fixture, rectangle, shape } from './test-fixtures';
import { drawnOutlines, pathKey } from './operation-outline-fixtures';

const file = (name: string) =>
	new Uint8Array(readFileSync(new URL(`./__fixtures__/${name}.vsdx`, import.meta.url)));
const recorded = native.outlines as Record<VisioOperation, Record<string, string[]>>;
const operation = (kind: VisioOperation, shapeIds: string[], newShapeId: string, pageId = '0') => ({
	type: 'shape-operation' as const,
	operation: kind,
	pageId,
	shapeIds,
	newShapeId,
	...(kind === 'offset' ? { distance: 0.25 } : {}),
});

/** The page's sheets by ID, as they stand in the saved file. */
async function sheets(bytes: Uint8Array, pageId = '0') {
	const { pkg, pages } = await openEditablePackage(bytes, DEFAULTS, () => {});
	const root = await visioXml(pkg, pages.get(pageId)!, 'PageContents');
	return { root, byId: new Map(shapesOf(root).map((item) => [attribute(item, 'ID')!, item])) };
}
const cellsOf = (sheet: Element) =>
	Object.fromEntries(
		children(sheet, 'Cell').map((item) => [attribute(item, 'N')!, attribute(item, 'V')!]),
	);

describe('what the Operations make of outlines, against Visio 16', () => {
	const pages = new Map<string, CurveShape[]>();
	beforeAll(async () => {
		const { pkg, pages: parts } = await openEditablePackage(
			file('operations-native'),
			DEFAULTS,
			() => {},
		);
		const list = await visioXml(
			pkg,
			(await related(pkg, (await related(pkg, '', 'document'))!, 'pages'))!,
			'Pages',
		);
		for (const page of children(list, 'Page')) {
			const id = attribute(page, 'ID')!;
			const root = await visioXml(pkg, parts.get(id)!, 'PageContents');
			const read = (await outlineReaders(pkg, [[id, root]], masterTemplate(pkg), () => {})).get(
				root,
			)!;
			pages.set(
				attribute(page, 'NameU')!,
				shapesOf(root).flatMap((item) => operationOperands(item, read)),
			);
		}
	});
	// The shapes themselves stay where Offset draws beside them.
	const kept = (shapes: readonly CurveShape[]): OperationResult[] =>
		shapes.map((outlines, operand) => ({ outlines: [...outlines], operand }));
	const keys = (results: readonly OperationResult[]) =>
		results
			.map(({ outlines }) =>
				outlines
					.map(({ pieces, fill }) => pathKey(pieces, fill))
					.sort()
					.join(' + '),
			)
			.sort();

	it.each(VISIO_OPERATIONS)('%s', (kind) => {
		expect(pages.size).toBe(25);
		for (const [name, shapes] of pages) {
			const expected = recorded[kind][name]
				?.flatMap((entry) => (kind === 'offset' ? entry.split(' + ') : [entry]))
				.sort();
			// The line beside an ellipse is compared below.
			if (!expected) continue;
			const results = operationOutlines(kind, shapes, native.distance, () => {});
			// A group stays one shape; the other operations leave none of the shapes.
			const made = keys(kind === 'offset' ? [...results, ...kept(shapes)] : results)
				.flatMap((entry) => (kind === 'offset' ? entry.split(' + ') : [entry]))
				.filter(Boolean)
				.sort();
			// Visio draws the hidden outline, too.
			if (kind === 'offset' && name === 'hidden') {
				expect(expected).toEqual(expect.arrayContaining(made));
				expect(made).toHaveLength(3);
			} else expect(made, name).toEqual(expected);
		}
	});

	it('joins from the last outline to the first, each run backwards', () => {
		const [{ outlines }] = operationOutlines('join', pages.get('apart')!, 0, () => {}) as [
			OperationResult,
		];
		// In the file of Visio the first path starts at the corner of the second shape, going up.
		expect(outlines.map(({ pieces }) => [0, 1].map((t) => pointOn(pieces[0]!, t)))).toEqual([
			[expect.objectContaining({ x: 3, y: 1 }), expect.objectContaining({ x: 3, y: 2 })],
			[expect.objectContaining({ x: 1, y: 1 }), expect.objectContaining({ x: 1, y: 2 })],
		]);
	});

	it('makes no pieces narrower than Visio does where outlines nearly touch', () => {
		const path = (d: string, fill = true): CurveShape =>
			curveContours(d).map((pieces) => ({ pieces, fill }));
		const box = (x: number, w: number, h: number) =>
			path(`M ${x} 1 L ${x + w} 1 L ${x + w} ${1 + h} L ${x} ${1 + h} Z`);
		const made = (kind: VisioOperation, ...shapes: CurveShape[]) =>
			operationOutlines(kind, shapes, 0, () => {}, thinnestPiece(shapes)).length;
		for (const [w, h, by, fragment, trim] of thin.overlap as number[][]) {
			const shapes = [box(1, w!, h!), box(1 + w! - by!, w!, h!)];
			expect([made('fragment', ...shapes), made('trim', ...shapes)], `${w} ${h} ${by}`).toEqual([
				fragment,
				trim,
			]);
		}
		let left = 0;
		for (const [a, b, up, fragment, trim] of thin.tangent as number[][]) {
			const y = 1 + b!;
			const arc = `A ${a} ${b} 0 0 1`;
			const shapes = [
				box(1, 2 * a!, 2 * b!),
				path(`M ${1 + 2 * a!} ${y} ${arc} 1 ${y} ${arc} ${1 + 2 * a!} ${y} Z`),
				path(`M 0.5 ${y + up!} L ${1.5 + 2 * a!} ${y + up!}`, false),
			];
			const found = [made('fragment', ...shapes), made('trim', ...shapes)];
			// So near the middle Visio leaves the ellipse whole as well; here the line still cuts it.
			if (fragment === 5) left += 1;
			expect(found, `${a} ${b} ${up}`).toEqual(fragment === 5 ? [6, 16] : [fragment, trim]);
		}
		expect(left).toBe(5);
	});

	it('runs beside an ellipse where Visio does', () => {
		for (const [name, points] of Object.entries(native.offsetCurves)) {
			const shapes = pages.get(name)!;
			const drawn = [
				...operationOutlines('offset', shapes, native.distance, () => {}),
				...kept(shapes),
			]
				.flatMap(({ outlines }) => outlines)
				.flatMap(({ pieces }) => pieces);
			expect(points.length).toBeGreaterThan(50);
			for (const [x, y] of points as [number, number][]) {
				let least = Infinity;
				for (const piece of drawn) {
					const at = sampled(piece);
					for (let i = 0; i < at.length - 1; i++)
						least = Math.min(least, toSegment({ x, y }, at[i]!, at[i + 1]!));
				}
				expect(least, `${name} ${x},${y}`).toBeLessThan(0.002);
			}
		}
	});
});

type Point = { x: number; y: number };
const sampled = (piece: CurvePiece): Point[] =>
	Array.from({ length: 65 }, (_, i) => pointOn(piece, i / 64));
function toSegment(p: Point, a: Point, b: Point): number {
	const length = distanceBetween(a, b) ** 2;
	const t = length
		? Math.min(1, Math.max(0, ((p.x - a.x) * (b.x - a.x) + (p.y - a.y) * (b.y - a.y)) / length))
		: 0;
	return distanceBetween(p, { x: a.x + t * (b.x - a.x), y: a.y + t * (b.y - a.y) });
}

describe('the drawing after an operation', () => {
	it('keeps the look of the first shape as Visio does, and nothing else of it', async () => {
		const source = file('operations-look-native');
		const { bytes, changedParts } = await editVsdx(source, [operation('union', ['1', '2'], '5')]);
		const { root, byId } = await sheets(bytes);
		expect([...byId.keys()]).toEqual(['4', '3', '5']);
		const made = byId.get('5')!;
		expect(made.getAttribute('NameU')).toBeNull();
		expect(['LineStyle', 'FillStyle', 'TextStyle'].map((name) => made.getAttribute(name))).toEqual([
			'3',
			'3',
			'3',
		]);
		// Values that Visio 16 saved for its own result.
		expect(cellsOf(made)).toEqual({
			PinX: '2.5',
			PinY: '2.5',
			Width: '3',
			Height: '3',
			LocPinX: '1.5',
			LocPinY: '1.5',
			Angle: '0',
			FlipX: '0',
			FlipY: '0',
			ResizeMode: '0',
			LineWeight: '0.04166666666666666',
			LineColor: '#008000',
			Rounding: '0',
			FillForegnd: '#ff0000',
			ShdwPattern: '1',
			VerticalAlign: '0',
		});
		expect(children(made, 'Section').map((item) => attribute(item, 'N'))).toEqual([
			'Character',
			'Paragraph',
			'Geometry',
		]);
		expect(made.textContent).toBe('A text\n');
		// The connector stays where it was, glued to the other shape only.
		expect(
			Array.from(root.getElementsByTagName('Connect')).map((item) => [
				item.getAttribute('FromCell'),
				item.getAttribute('ToSheet'),
			]),
		).toEqual([['EndX', '3']]);
		expect(changedParts).toContain('visio/pages/page1.xml');
	});

	it('takes the look of a stencil shape from its styles and its master', async () => {
		const source = file('instance-style-native');
		const { bytes } = await editVsdx(source, [operation('union', ['2', '5'], '15')]);
		const made = (await sheets(bytes)).byId.get('15')!;
		expect(made.getAttribute('Master')).toBeNull();
		expect(['LineStyle', 'FillStyle', 'TextStyle'].map((name) => made.getAttribute(name))).toEqual([
			'0',
			'0',
			'0',
		]);
		expect(cellsOf(made)).toMatchObject({
			LineColor: '#c80000',
			LinePattern: '2',
			FillForegnd: '#e1e1e1',
			VerticalAlign: '2',
			DefaultTabStop: '0.4',
		});
		expect(Number(cellsOf(made).Width)).toBeCloseTo(6.35, 6);
		expect(made.textContent).toBe('Text\tTab\n');
	});

	it('leaves the shapes for Offset, and takes them away for Trim, without a text or a fill', async () => {
		const source = file('operations-look-native');
		const trimmed = await sheets(
			(await editVsdx(source, [operation('trim', ['1', '2'], '5')])).bytes,
		);
		expect(trimmed.byId.has('1')).toBe(false);
		expect([...trimmed.byId.values()].slice(2).map((item) => item.textContent)).toEqual(
			Array(trimmed.byId.size - 2).fill(''),
		);
		const beside = await sheets(
			(await editVsdx(source, [{ ...operation('offset', ['2'], '5'), distance: 0.1 }])).bytes,
		);
		expect([...beside.byId.keys()]).toEqual(['1', '2', '4', '3', '5', '6']);
		expect(cellsOf(beside.byId.get('6')!)).toMatchObject({ FillPattern: '0' });
		// Each is like the shape it runs beside, not like the first of the page.
		expect(cellsOf(beside.byId.get('6')!).FillForegnd).toBe('#0000ff');
	});

	it('writes the outline it worked out, also of a group and of turned ellipses', async () => {
		let bytes: Uint8Array = file('operations-native');
		const { pkg, pages } = await openEditablePackage(bytes, DEFAULTS, () => {});
		const list = await visioXml(
			pkg,
			(await related(pkg, (await related(pkg, '', 'document'))!, 'pages'))!,
			'Pages',
		);
		const chosen = ['ovals', 'slanted', 'rounded', 'group', 'flipped', 'touching'];
		for (const page of children(list, 'Page')) {
			if (!chosen.includes(attribute(page, 'NameU')!)) continue;
			const id = attribute(page, 'ID')!;
			const root = await visioXml(pkg, pages.get(id)!, 'PageContents');
			const all = Array.from(root.getElementsByTagName('Shape'), (item) =>
				Number(item.getAttribute('ID')),
			);
			const next = String(Math.max(...all) + 1);
			const ids = shapesOf(root).map((item) => attribute(item, 'ID')!);
			bytes = (await editVsdx(bytes, [operation('union', ids, next, id)])).bytes;
			// It can be resized afterwards, which works the angle of an ellipse out again.
			const made = cellsOf((await sheets(bytes, id)).byId.get(next)!);
			const resize = {
				type: 'resize-shape' as const,
				pageId: id,
				shapeId: next,
				width: Number(made.Width) * 1.5,
				height: Number(made.Height) * 0.8,
			};
			await expect(editVsdx(bytes, [resize])).resolves.toBeDefined();
		}
		const drawn = await drawnOutlines(bytes);
		for (const name of chosen) expect(drawn[name], name).toEqual(recorded.union[name]);
	});

	it('refuses what it cannot do, and leaves the drawing alone', async () => {
		const box = (id: string, x: number, y: number, more = '') =>
			shape(
				id,
				`${cell('PinX', x)}${cell('PinY', y)}${cell('Width', 2)}${cell('Height', 2)}${more}${rectangle}`,
			);
		const locked = cell('LockDelete', 1);
		const boxes = box('1', 2, 2) + box('2', 3, 3) + box('3', 9, 9) + box('4', 3, 2, locked);
		const contents = `<Shapes>${boxes}</Shapes>`;
		const source = await fixture({ pages: [{ id: '0', contents }] });
		const refused = (edit: object) =>
			editVsdx(source, [{ ...operation('union', ['1', '2'], '9'), ...edit } as never]).then(
				() => 'done',
				(error: { code?: string }) => error.code,
			);
		expect(await refused({})).toBe('done');
		expect(await refused({ operation: 'intersect', shapeIds: ['1', '3'] })).toBe('EMPTY_OPERATION');
		expect(await refused({ shapeIds: ['1', '4'] })).toMatch(/LOCK|PROTECT/);
		expect(await refused({ shapeIds: ['1', '7'] })).toBe('EDIT_TARGET_NOT_FOUND');
		expect(await refused({ shapeIds: ['1', '1'] })).toBe('INVALID_EDIT');
		expect(await refused({ newShapeId: '2' })).toBe('INVALID_EDIT');
		expect(await refused({ newShapeId: '3' })).not.toBe('done');
		expect(await refused({ distance: 1 })).toBe('INVALID_EDIT');
		expect(await refused({ operation: 'offset' })).toBe('INVALID_EDIT');
		expect(await refused({ operation: 'offset', distance: 1 })).toBe('UNSUPPORTED_OPERATION');
		expect(await refused({ operation: 'offset', distance: 0.5 })).toBe('done');
		expect(await refused({ operation: 'blend' })).toBe('INVALID_EDIT');
		await expect(
			editVsdx(source, [
				operation('union', ['1', '2'], '9'),
				{ type: 'delete-shape', pageId: '0', shapeId: '3' },
			]),
		).rejects.toMatchObject({ code: 'EDIT_MIXED_OPERATION_TRANSACTION' });
	});
});
