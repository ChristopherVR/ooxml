import { describe, expect, it } from 'vitest';
import { editVsdx, type VisioEdit } from './edit';
import { parseVsdx } from './parser';
import { cell as c, fixture, rectangle, row, section, shape, xml } from './test-fixtures';

const on = { pageId: '0' } as const;
const box = (id: string, x: number, width: number, angle = 0) =>
	shape(
		id,
		c('PinX', x) +
			c('PinY', 1) +
			c('Width', width) +
			c('Height', 0.5) +
			c('LocPinX', width / 2, 'Width*0.5') +
			c('LocPinY', 0.25, 'Height*0.5') +
			c('Angle', angle) +
			rectangle,
	);
const walk = (name: string, value: number) =>
	c(name, value, '_WALKGLUE(BegTrigger,EndTrigger,WalkPreference)');
const line = shape(
	'7',
	c('PinX', 1.125, '(BeginX+EndX)/2') +
		c('PinY', 1, '(BeginY+EndY)/2') +
		c('Width', 0.25, 'EndX-BeginX') +
		c('Height', 0) +
		walk('BeginX', 1) +
		walk('BeginY', 1) +
		walk('EndX', 1.25) +
		walk('EndY', 1) +
		c('BegTrigger', 2, '_XFTRIGGER(Sheet.5!EventXFMod)') +
		c('EndTrigger', 2, '_XFTRIGGER(Sheet.6!EventXFMod)') +
		section(
			'Geometry',
			row(1, 'MoveTo', c('X', 0, 'Width*0') + c('Y', 0, 'Height*0')) +
				row(2, 'LineTo', c('X', 0.25, 'Width*1') + c('Y', 0, 'Height*1')),
		),
);
const connects =
	'<Connect FromSheet="7" FromCell="BeginX" FromPart="9" ToSheet="5" ToCell="PinX" ToPart="3"/>' +
	'<Connect FromSheet="7" FromCell="EndX" FromPart="12" ToSheet="6" ToCell="PinX" ToPart="3"/>';
const kinds = {
	'two shapes': [box('5', 0.5, 1) + box('6', 1.625, 0.75), ''],
	'a turned shape': [box('5', 0.5, 1) + box('6', 2, 0.75, Math.PI / 6), ''],
	'a glued line': [box('5', 0.5, 1) + box('6', 1.625, 0.75) + line, connects],
} as const;
const drawing = ([shapes, glue]: readonly [string, string]) =>
	fixture({
		masters: [{ id: '2', shapes }],
		edit: (zip) =>
			void zip.file(
				'visio/masters/master1.xml',
				xml('MasterContents', `<Shapes>${shapes}</Shapes><Connects>${glue}</Connects>`),
			),
	});
const drop = (shapeId: string, x: number): VisioEdit => ({
	...on,
	type: 'insert-master-instance',
	shapeId,
	masterId: '2',
	x,
	y: 5,
});
const rect = (shapeId: string, x: number): VisioEdit => ({
	...on,
	type: 'create-rectangle',
	shapeId,
	x,
	y: 8,
	width: 1,
	height: 1,
});

describe.each(Object.entries(kinds))('a dropped master of %s', (_name, kind) => {
	it('leaves the rest of the drawing editable, and can be edited and deleted', async () => {
		let bytes = await drawing(kind);
		const edit = async (...edits: VisioEdit[]) => {
			bytes = (await editVsdx(bytes, edits)).bytes;
			return (await parseVsdx(bytes)).pages[0]!;
		};
		// Every edit works on the saved package, so the second round is after a reopen.
		for (const round of [0, 1]) {
			const [group, other, third] = [20, 40, 41].map((id) => String(id + round * 30)) as [
				string,
				string,
				string,
			];
			const dropped = await edit(drop(group, 4));
			const size = dropped.shapes.find((item) => item.id === group)!;
			await edit(rect(other, 2), rect(third, 6));
			await edit({ ...on, type: 'move-shape', shapeId: other, x: 3, y: 9 });
			await edit({ ...on, type: 'resize-shape', shapeId: other, width: 2, height: 1 });
			await edit({ ...on, type: 'rotate-shape', shapeId: other, angle: 0.5 });
			await edit({ ...on, type: 'reorder-shape', shapeId: other, order: 'front' });
			await edit({ ...on, type: 'delete-shape', shapeId: other });

			const moved = await edit({ ...on, type: 'move-shape', shapeId: group, x: 5, y: 6 });
			const found = moved.shapes.find((item) => item.id === group)!;
			expect(found.rotation).toMatchObject({ pinX: 5, pinY: 6 });
			expect(found.children.map((item) => item.transform)).toEqual(
				size.children.map((item) => item.transform),
			);
			await edit({ ...on, type: 'rotate-shape', shapeId: group, angle: 0.5 });
			const wide = await edit({
				...on,
				type: 'resize-shape',
				shapeId: group,
				width: size.width * 2,
				height: size.height,
			});
			const scaled = wide.shapes.find((item) => item.id === group)!;
			expect(scaled.width).toBeCloseTo(size.width * 2);
			expect(scaled.children[0]!.width).toBeCloseTo(size.children[0]!.width * 2);
			// A glued line still joins the facing sides of the two shapes.
			const [begin, end, joined] = scaled.children;
			if (joined) {
				expect(joined.width).toBeCloseTo(0.5);
				expect(joined.rotation!.pinX - joined.width / 2).toBeCloseTo(
					begin!.rotation!.pinX + begin!.width / 2,
				);
				expect(joined.rotation!.pinX + joined.width / 2).toBeCloseTo(
					end!.rotation!.pinX - end!.width / 2,
				);
			}
			await edit({ ...on, type: 'reorder-shape', shapeId: group, order: 'front' });
			const last = await edit({ ...on, type: 'delete-shape', shapeId: group });
			expect(last.shapes.map((item) => item.id)).not.toContain(group);
			expect(last.connectors).toEqual([]);
		}
	});
});
