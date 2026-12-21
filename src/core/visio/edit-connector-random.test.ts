// Random edits of connected shapes, groups and dropped masters (also ones with several top-level
// shapes, with and without a glued line between them). An edit may be refused, but a drawing is
// never damaged: glue names shapes that exist and holds the ends on them, nothing that was not
// edited moves, and an unrelated shape can always be added. Set VISIO_CONNECTOR_SEEDS
// (`from-to`) to run more than the few seeds a CI run has time for.
import { describe, expect, it } from 'vitest';
import { generator } from './collab/test-support/random-edits';
import { editVsdx, type VisioEdit } from './edit';
import type { VisioPage, VisioShape } from './model';
import { VisioPackageError } from './package-common';
import { parseVsdx } from './parser';
import { cell as c, fixture, rectangle, row, section, shape, xml } from './test-fixtures';
import { visioGroupCommand, visioUngroupCommand } from './ui/shape-group';

const [from, to] = (process.env.VISIO_CONNECTOR_SEEDS ?? '1-12').split('-').map(Number);
const seeds = Array.from({ length: (to ?? from!) - from! + 1 }, (_, i) => from! + i);
const STEPS = 20;

const box = (id: string, x: number, angle = 0) =>
	shape(
		id,
		c('PinX', x) +
			c('PinY', 1) +
			c('Width', 1) +
			c('Height', 0.5) +
			c('LocPinX', 0.5, 'Width*0.5') +
			c('LocPinY', 0.25, 'Height*0.5') +
			c('Angle', angle) +
			rectangle,
		'Type="Shape"',
	);
const walk = (name: string, value: number) =>
	c(name, value, '_WALKGLUE(BegTrigger,EndTrigger,WalkPreference)');
const line = shape(
	'7',
	c('PinX', 1.25, '(BeginX+EndX)/2') +
		c('PinY', 1, '(BeginY+EndY)/2') +
		c('Width', 0.5, 'EndX-BeginX') +
		c('Height', 0) +
		walk('BeginX', 1) +
		walk('BeginY', 1) +
		walk('EndX', 1.5) +
		walk('EndY', 1) +
		c('BegTrigger', 2, '_XFTRIGGER(Sheet.5!EventXFMod)') +
		c('EndTrigger', 2, '_XFTRIGGER(Sheet.6!EventXFMod)') +
		section(
			'Geometry',
			row(1, 'MoveTo', c('X', 0, 'Width*0') + c('Y', 0, 'Height*0')) +
				row(2, 'LineTo', c('X', 0.5, 'Width*1') + c('Y', 0, 'Height*1')),
		),
);
const glue =
	'<Connects><Connect FromSheet="7" FromCell="BeginX" FromPart="9" ToSheet="5" ToCell="PinX" ToPart="3"/>' +
	'<Connect FromSheet="7" FromCell="EndX" FromPart="12" ToSheet="6" ToCell="PinX" ToPart="3"/></Connects>';
/** One shape; two; two of which one is turned; two with a line glued between them. */
const MASTERS = [
	box('5', 0.5),
	box('5', 0.5) + box('6', 2),
	box('5', 0.5) + box('6', 2, 0.5),
	box('5', 0.5) + box('6', 2) + line,
];
const drawing = () =>
	fixture({
		masters: MASTERS.map((shapes, i) => ({ id: String(i + 2), shapes })),
		pages: [{ id: '0', contents: '<Shapes/>' }],
		edit: (zip) =>
			void zip.file(
				'visio/masters/master4.xml',
				xml('MasterContents', `<Shapes>${MASTERS[3]}</Shapes>${glue}`),
			),
	});

const every = (shapes: readonly VisioShape[]): VisioShape[] =>
	shapes.flatMap((item) => [item, ...every(item.children)]);
const isLine = (item: VisioShape) => item.lineEnds !== undefined;
type Matrix = readonly number[];
const times = (a: Matrix, x: number, y: number) => [
	a[0]! * x + a[2]! * y + a[4]!,
	a[1]! * x + a[3]! * y + a[5]!,
];
/** The page corners of every shape that is not a line, by id, and each shape's outer frame. */
function placed(page: VisioPage) {
	const corners = new Map<string, number[]>();
	const inner = new Map<string, (x: number, y: number) => number[]>();
	const visit = (item: VisioShape, out: (x: number, y: number) => number[]): void => {
		const own = (x: number, y: number) => {
			const [px, py] = times(item.transform, x, y);
			return out(px!, py!);
		};
		inner.set(item.id, own);
		if (!isLine(item)) corners.set(item.id, [...own(0, 0), ...own(item.width, item.height)]);
		for (const child of item.children) visit(child, own);
	};
	for (const item of page.shapes) visit(item, (x, y) => [x, y]);
	return { corners, inner };
}

async function run(seed: number): Promise<number> {
	const next = generator(seed);
	const pick = <T>(list: readonly T[]): T | undefined => list[next(list.length || 1)];
	const log: string[] = [];
	let bytes = await drawing();
	let page = (await parseVsdx(bytes)).pages[0]!;
	const pageId = page.id;
	const on = { pageId };
	let id = 100;
	let done = 0;
	const at = () => ({ x: 1 + next(40) / 4, y: 1 + next(40) / 4 });
	const choose = (): VisioEdit | undefined => {
		const top = page.shapes;
		const solid = top.filter((item) => !isLine(item));
		const target = pick(top);
		switch (log.length < 4 ? next(3) : next(9)) {
			case 0:
				return {
					...on,
					type: 'create-rectangle',
					shapeId: String((id += 20)),
					...at(),
					width: 1,
					height: 1,
				};
			case 1:
			case 2:
				return {
					...on,
					type: 'insert-master-instance',
					shapeId: String((id += 20)),
					masterId: String(2 + next(MASTERS.length)),
					...at(),
				};
			case 3: {
				const [a, b] = [pick(solid), pick(solid)];
				if (!a || !b || a === b) return undefined;
				return {
					...on,
					type: 'create-line',
					shapeId: String((id += 20)),
					beginX: 1,
					beginY: 1,
					endX: 5,
					endY: 5,
					route: pick(['straight', 'right-angle', 'curved'] as const)!,
					connect: { begin: a.id, end: b.id },
				};
			}
			case 4:
				if (next(3)) return target && { ...on, type: 'move-shape', shapeId: target.id, ...at() };
				return (
					target && {
						...on,
						type: 'set-sheet-cell',
						shapeId: target.id,
						...pick([
							{ cell: 'PinX', formula: `${next(10)} in` },
							{ cell: 'PinY', formula: `${next(10)} in` },
							{ cell: 'Angle', formula: `${next(3)} rad` },
						])!,
					}
				);
			case 5:
				return target && { ...on, type: 'rotate-shape', shapeId: target.id, angle: next(6) / 2 };
			case 6:
				return (
					target && {
						...on,
						type: 'resize-shape',
						shapeId: target.id,
						width: 1 + next(8) / 2,
						height: 1 + next(8) / 2,
					}
				);
			case 7: {
				if (next(2)) {
					const group = pick(solid.filter((item) => item.kind === 'group'));
					return group && visioUngroupCommand(page, [group.id]);
				}
				const ids = top.filter(() => next(2)).map((item) => item.id);
				return visioGroupCommand(page, ids);
			}
			default:
				return target && { ...on, type: 'delete-shape', shapeId: target.id };
		}
	};
	try {
		for (let step = 0; step < STEPS; step++) {
			const edit = choose();
			if (!edit) continue;
			log.push(JSON.stringify(edit));
			const before = placed(page).corners;
			let result: Uint8Array;
			try {
				result = (await editVsdx(bytes, [edit])).bytes;
			} catch (error) {
				if (!(error instanceof VisioPackageError)) throw error;
				log.push(`  refused: ${error.code} ${error.message}`);
				// Nothing that is in the drawing may stop an unrelated shape.
				expect(edit.type).not.toMatch(/^(?:create-rectangle|insert-master-instance)$/);
				continue;
			}
			done++;
			bytes = result;
			page = (await parseVsdx(bytes)).pages[0]!;
			const all = new Map(every(page.shapes).map((item) => [item.id, item]));
			const { corners, inner } = placed(page);
			// Group and ungroup leave everything in place; any other edit moves its target only.
			const edited = 'shapeId' in edit ? page.shapes.find((s) => s.id === edit.shapeId) : undefined;
			const own = new Set(
				/group/.test(edit.type) ? [] : every(edited ? [edited] : []).map((s) => s.id),
			);
			for (const [shapeId, points] of corners) {
				const old = before.get(shapeId);
				if (!old || own.has(shapeId)) continue;
				points.forEach((value, i) => expect(value, `shape ${shapeId}`).toBeCloseTo(old[i]!, 5));
			}
			for (const row of page.connectors) {
				const connector = all.get(row.fromShapeId);
				const target = all.get(row.toShapeId);
				expect(connector, `connector ${row.fromShapeId}`).toBeDefined();
				expect(target, `glued shape ${row.toShapeId}`).toBeDefined();
				// The end, on the page, against the target's page corners.
				const ends = connector!.lineEnds!;
				const { x, y } = row.fromCell.startsWith('Begin') ? ends.begin : ends.end;
				const end = inner.get(connector!.id)!(x, y);
				const own = inner.get(target!.id)!;
				const points = [
					own(0, 0),
					own(target!.width, 0),
					own(0, target!.height),
					own(target!.width, target!.height),
				];
				for (const axis of [0, 1]) {
					const range = points.map((point) => point[axis]!);
					const where = `${row.fromShapeId}.${row.fromCell} on ${row.toShapeId}`;
					expect(end[axis], where).toBeGreaterThanOrEqual(Math.min(...range) - 1e-4);
					expect(end[axis], where).toBeLessThanOrEqual(Math.max(...range) + 1e-4);
				}
			}
		}
	} catch (error) {
		if (error instanceof Error) error.message += `\nseed ${seed}\n${log.join('\n')}`;
		throw error;
	}
	return done;
}

describe('random edits of connected shapes and dropped masters', () => {
	it.each(seeds)('seed %i', async (seed) => {
		expect(await run(seed)).toBeGreaterThan(4);
	});
});
