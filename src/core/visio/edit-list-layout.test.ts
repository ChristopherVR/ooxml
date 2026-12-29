import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { editVsdx, type VisioEdit } from './edit';
import { topShape } from './edit-connector';
import { cells } from './edit-geometry-cells';
import { VisioPackage } from './package';
import { parseVsdx } from './parser';
import { attribute } from './sheet';
import { c, row } from './stencil-line-test-fixtures';
import { fixture, shape } from './test-fixtures';
import { visioContainerUpkeep, visioWithContainerMembers } from './ui/diagram-parts';

type Frame = [x: number, y: number, width: number, height: number];
interface Layout {
	direction: number;
	alignment: number;
	resize: number;
	listAngle: number;
	flip: boolean;
	memberAngle: number;
	steps: { list: Frame; order: number[]; items: Frame[] }[];
}
interface Rule {
	rules: Record<string, string>;
	categories: string;
	item: boolean;
	member: boolean | null;
	list: string;
	shape: string;
	frame: Frame;
	place: Frame;
}
/** Recorded with scripts/office/visio/record-visio-list-layout.ps1; see list-layout-native.md. */
const { cases, membership, locks } = JSON.parse(
	readFileSync(new URL('./__fixtures__/list-layout-native.json', import.meta.url), 'utf8'),
) as { cases: Layout[]; membership: Rule[]; locks: { reordered: boolean; order: number[] }[] };

const user = (name: string, value: string | number) =>
	`<Row N="${name}"><Cell N="Value" V="${value}"${typeof value === 'string' ? ` U="STR" F="&quot;${value}&quot;"` : ''}/></Row>`;
const sheet = (
	id: string,
	[x, y, width, height]: Frame,
	rows = '',
	relations?: string,
	pose = '',
) =>
	shape(
		id,
		c('PinX', x) +
			c('PinY', y) +
			c('Width', width) +
			c('Height', height) +
			c('LocPinX', width / 2, 'Width*0.5') +
			c('LocPinY', height / 2, 'Height*0.5') +
			pose +
			(relations ? c('Relationships', 0, relations) : '') +
			(rows ? `<Section N="User">${rows}</Section>` : '') +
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
						c('X', px! * width, `Width*${px}`) + c('Y', py! * height, `Height*${py}`),
					),
				)
				.join('')}</Section>`,
		'Type="Shape"',
	);
const refs = (kind: number, ids: readonly string[]) =>
	`SUM(DEPENDSON(${kind}${ids.map((id) => `,Sheet.${id}!SheetRef()`).join('')}))`;
const list = (
	rules: Record<string, string>,
	options: Partial<Layout>,
	members: string[],
	more: Record<string, number> = {},
) =>
	sheet(
		'1',
		[8, 6.5, 6, 3],
		user('msvStructureType', 'List') +
			user('msvSDListDirection', options.direction ?? 0) +
			user('msvSDListAlignment', options.alignment ?? 1) +
			user('msvSDListSpacing', 0.25) +
			user('msvSDContainerMargin', 0.125) +
			user('msvSDContainerResize', options.resize ?? 0) +
			Object.entries({ ...rules, ...more })
				.map(([name, value]) => user(name, value))
				.join(''),
		members.length ? refs(2, members) : undefined,
		c('Angle', ((options.listAngle ?? 0) * Math.PI) / 180) + c('FlipX', options.flip ? 1 : 0),
	);
const drawing = (shapes: string) =>
	fixture({ pages: [{ id: '0', contents: `<Shapes>${shapes}</Shapes>` }] });
const page = async (bytes: Uint8Array) => (await parseVsdx(bytes)).pages[0]!;
async function drag(bytes: Uint8Array, shapeId: string, x: number, y: number) {
	const command: VisioEdit = { type: 'move-shape', pageId: '0', shapeId, x, y };
	const upkeep = visioContainerUpkeep(await page(bytes), [command])!;
	return (await editVsdx(bytes, [command, upkeep])).bytes;
}
async function read(bytes: Uint8Array) {
	const { shapes } = await page(bytes);
	const frame = (id: string): Frame => {
		const { rotation, width, height } = shapes.find((item) => item.id === id)!;
		return [rotation!.pinX, rotation!.pinY, width, height];
	};
	const structure = shapes.find((item) => item.id === '1')!.structure;
	return { frame, structure: structure?.type === 'list' ? structure : undefined };
}
const near = (got: Frame, want: Frame, what: string) =>
	got.forEach((value, index) => expect(value, `${what} ${index}`).toBeCloseTo(want[index]!, 5));

describe('lists as Visio 16 lays them out', () => {
	it.each(cases.map((item) => [JSON.stringify({ ...item, steps: undefined }), item] as const))(
		'%s',
		async (_, item) => {
			const sizes = item.steps[2]!.items;
			// Inside the first frame in reading order, but not in their places.
			const along = [-1.2, 0, 1.2].map((at) => (item.direction % 3 === 0 ? at : -at));
			const start = sizes.map(([, , width, height], index): Frame =>
				item.direction < 2
					? [8 + along[index]!, 6.6, width, height]
					: [8.1, 6.5 + along[index]!, width, height],
			);
			let bytes = await drawing(
				list({}, item, ['2', '3', '4']) +
					start
						.map((frame, index) =>
							sheet(
								String(index + 2),
								frame,
								'',
								refs(5, ['1']),
								c('Angle', index === 1 ? (item.memberAngle * Math.PI) / 180 : 0),
							),
						)
						.join(''),
			);
			const check = async (step: Layout['steps'][number], what: string) => {
				const { frame, structure } = await read(bytes);
				expect(structure!.memberIds).toEqual(step.order.map((index) => String(index + 2)));
				step.items.forEach((place, index) =>
					near(frame(String(index + 2)), place, `${what}, item ${index}`),
				);
				near(frame('1'), step.list, `${what}, list`);
			};
			bytes = await drag(bytes, '3', start[1]![0] + 0.01, start[1]![1]);
			await check(item.steps[2]!, 'placed');
			// The first item goes just past the middle of the last one.
			const last = item.steps[2]!.items[2]!;
			const by = item.direction % 3 === 0 ? 0.01 : -0.01;
			bytes = await drag(
				bytes,
				'2',
				last[0] + (item.direction < 2 ? by : 0),
				last[1] + (item.direction < 2 ? 0 : by),
			);
			await check(item.steps[3]!, 'reordered');
		},
	);

	it.each(membership.map((item) => [JSON.stringify(item.rules), item] as const))(
		'lets a shape in by the rules %s',
		async (_, item) => {
			const before = await drawing(
				list(item.rules, {}, []) + sheet('2', [1, 1, 1, 1], user('msvShapeCategories', 'Red')),
			);
			const bytes = await drag(before, '2', item.place[0], item.place[1]);
			const { frame, structure } = await read(bytes);
			expect(structure!.memberIds).toEqual(item.item ? ['2'] : []);
			expect(structure!.looseMemberIds).toEqual(item.member ? ['2'] : undefined);
			near(frame('1'), item.frame, 'list');
			near(frame('2'), item.place, 'shape');
			const root = await (await VisioPackage.open(bytes)).readXml('visio/pages/page1.xml');
			const relations = ['1', '2'].map(
				(id) => attribute(cells(topShape(root, id)!).get('Relationships'), 'F') ?? 'FALSE',
			);
			expect(relations).toEqual([item.list, item.shape]);
		},
	);

	it('moves a member of the container with the list and lets it leave or become an item', async () => {
		const rule = { msvSDListRequiredCategories: 'Blue' };
		const start = await drawing(
			list(rule, {}, ['3']) +
				sheet('2', [1, 1, 1, 1], user('msvShapeCategories', 'Red')) +
				sheet('3', [6, 6, 1, 1], user('msvShapeCategories', 'Blue'), refs(5, ['1'])),
		);
		const joined = await drag(start, '2', 8, 6.5);
		expect((await read(joined)).structure).toMatchObject({
			memberIds: ['3'],
			looseMemberIds: ['2'],
		});
		expect(visioWithContainerMembers(await page(joined), ['1'])).toEqual(['1', '3', '2']);
		const gone = await drag(joined, '2', 1, 1);
		expect((await read(gone)).structure!.looseMemberIds).toBeUndefined();
		const deleted = await editVsdx(joined, [{ type: 'delete-shape', pageId: '0', shapeId: '2' }]);
		expect((await read(deleted.bytes)).structure!.looseMemberIds).toBeUndefined();
	});

	it('makes an item of a member of the container, which it is then no longer', async () => {
		const start = await drawing(
			list({}, {}, []).replace('<Section N="User">', `${c('Relationships', 0, refs(1, ['2']))}$&`) +
				sheet('2', [6, 6, 1, 1], '', refs(4, ['1'])),
		);
		expect((await read(start)).structure).toMatchObject({ memberIds: [], looseMemberIds: ['2'] });
		const { bytes } = await editVsdx(start, [
			{ type: 'set-container-members', pageId: '0', shapeId: '1', memberIds: ['2'] },
		]);
		const { structure } = await read(bytes);
		expect(structure!.memberIds).toEqual(['2']);
		expect(structure!.looseMemberIds).toBeUndefined();
		const root = await (await VisioPackage.open(bytes)).readXml('visio/pages/page1.xml');
		const back = attribute(cells(topShape(root, '2')!).get('Relationships'), 'F');
		expect(back).toBe('SUM(DEPENDSON(5,Sheet.1!SheetRef()))');
	});

	it('keeps the order of a locked list, as Visio does without msvSDListNoReorder too', async () => {
		expect(locks.map(({ reordered, order }) => [reordered, order])).toEqual(
			locks.map(() => [false, [0, 1]]),
		);
		const bytes = await drawing(
			list({}, {}, ['2', '3'], { msvSDContainerLocked: 1 }) +
				sheet('2', [6, 6.5, 1, 1], '', refs(5, ['1'])) +
				sheet('3', [8, 6.5, 1, 1], '', refs(5, ['1'])),
		);
		const { structure } = await read(await drag(bytes, '2', 9, 6.5));
		expect(structure!.memberIds).toEqual(['2', '3']);
	});
});
