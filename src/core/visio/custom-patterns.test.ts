import { describe, expect, it } from 'vitest';
import { editVsdx } from './edit';
import { parseVsdx } from './parser';
import { box, draw, ink, line, use } from './pattern-test-fixtures';
import { cell, rectangle, relation, relations, section, row, shape } from './test-fixtures';
import { bmpPicture } from './picture-test-fixtures';

describe('custom patterns', () => {
	it('repeats a line pattern a whole number of times, in the colour of the line', async () => {
		const { pattern, notices } = await draw(
			line(1.02, cell('LinePattern', 254, use('Dots')) + cell('LineColor', '#ff0000')),
			[{ name: 'dots', flags: 1 }],
		);
		expect(notices).toEqual([]);
		expect(pattern!.line).toHaveLength(1);
		expect(pattern!.line![0]!.style.fill).toBe('#ff0000');
		expect(pattern!.line![0]!.path.match(/m/gi)).toHaveLength(10);
	});
	it.each([
		['names no master', use('Gone'), 'its master is missing'],
		['names a master of another kind', use('fill'), 'its master is missing'],
		['has no name', 'USE()', 'its formula does not name one master'],
		['reads a cell that is not there', 'USE(User.gone)', 'its formula does not name one master'],
		['refers to itself', 'SETATREF(LinePattern)', 'its formula does not name one master'],
		['is absent', '', 'its formula does not name one master'],
	])('shows a solid line and says why where the formula %s', async (_, formula, reason) => {
		const { shape: drawn, notices } = await draw(line(1, cell('LinePattern', 254, formula)), [
			{ name: 'dots', flags: 1 },
			{ name: 'fill', flags: 4 },
		]);
		expect(drawn.geometry[0]!.pattern).toBeUndefined();
		expect(notices).toEqual([
			{
				code: 'unsupported-custom-line-pattern',
				message: expect.stringContaining(reason),
				shapeId: '1',
			},
		]);
	});
	it('does not follow a pattern inside a pattern, not even into itself', async () => {
		const nested =
			cell('FillForegnd', '#00ff00') +
			cell('FillPattern', 254, use('loop')) +
			cell('LinePattern', 254, use('loop line'));
		const { pattern, notices } = await draw(
			shape('1', box(1) + cell('FillPattern', 254, use('loop')) + rectangle),
			[
				{ name: 'loop', flags: 4, shapes: shape('5', box(0.5) + nested + rectangle) },
				{ name: 'loop line', flags: 1, shapes: shape('5', box(0.5) + nested + rectangle) },
			],
		);
		expect(notices).toEqual([]);
		expect(pattern!.fill).toHaveLength(1);
		expect(pattern!.fill![0]!.style).toMatchObject({ fill: '#00ff00', linePattern: 0 });
	});
	it('stops at a limit where a pattern would repeat without end', async () => {
		const started = performance.now();
		const { shape: drawn, notices } = await draw(
			shape('1', box(100) + cell('FillPattern', 254, use('dust')) + rectangle),
			[{ name: 'dust', flags: 4, size: 0.0001 }],
		);
		expect(performance.now() - started).toBeLessThan(5000);
		expect(drawn.geometry[0]!.pattern).toBeUndefined();
		expect(notices).toEqual([
			{
				code: 'unsupported-fill-pattern',
				message:
					'A custom fill pattern is not drawn: it repeats too often; the foreground color is shown.',
				shapeId: '1',
			},
		]);
	});
	it('refuses a master with more shapes than a pattern may hold', async () => {
		const many = Array.from({ length: 501 }, (_, i) => shape(String(i + 5), box(0.2) + rectangle));
		const { pattern, notices } = await draw(line(1, cell('LinePattern', 254, use('many'))), [
			{ name: 'many', flags: 1, shapes: many.join('') },
		]);
		expect(pattern).toBeUndefined();
		expect(notices[0]!.message).toContain('its master is too large to repeat');
	});
	it('keeps the drawing readable when many shapes share the limits of a page', async () => {
		const shapes = Array.from({ length: 60 }, (_, i) =>
			shape(String(i + 1), box(8) + cell('FillPattern', 254, use('fine')) + rectangle),
		);
		const { model, notices } = await draw(shapes.join(''), [
			{ name: 'fine', flags: 4, size: 0.08 },
		]);
		const drawn = model.pages[0]!.shapes.filter(({ geometry }) => geometry[0]!.pattern);
		expect(drawn.length).toBeGreaterThan(0);
		expect(drawn.length + notices.length).toBe(60);
		const written = drawn.flatMap(({ geometry }) => geometry[0]!.pattern!.fill!);
		expect(written.reduce((sum, { path }) => sum + path.length, 0)).toBeLessThan(4_000_001);
	});
	it('puts a line end on the end point and cuts the line at its back edge', async () => {
		const { pattern } = await draw(
			line(1, cell('EndArrow', 254, use('end')) + cell('EndArrowSize', 2)),
			[{ name: 'end', flags: 2 }],
		);
		// As wide as the line; the pin (its middle) lies on the end point.
		expect(pattern!.over).toHaveLength(1);
		expect(pattern!.path).toBe('M 0 0 L 0.95 0');
	});
	it('runs a line shorter than its ends the other way round', async () => {
		const ends = cell('BeginArrow', 254, use('end')) + cell('EndArrow', 254, use('end'));
		const { pattern } = await draw(line(0.04, ends), [{ name: 'end', flags: 2 }]);
		const [x0, , x1] = pattern!.path!.match(/-?[\d.]+(e-\d+)?/g)!.map(Number);
		expect(x0).toBeCloseTo(0.05, 9);
		expect(x1).toBeCloseTo(-0.01, 9);
	});
	it('reads a quote in the name of a master, which its formula doubles', async () => {
		const { pattern, notices } = await draw(
			line(1, cell('LinePattern', 254, use('a &quot;&quot;b&quot;&quot; c'))),
			[{ name: 'a &quot;b&quot; c', flags: 1 }],
		);
		expect([pattern!.line!.length, notices]).toEqual([1, []]);
	});
	it('starts a fill at the lower left of all sections the shape shows', async () => {
		const part = (x: number, y: number, cells: string, index: number) =>
			section(
				'Geometry',
				cells +
					[
						[0, 0],
						[0.4, 0],
						[0.4, 0.4],
						[0, 0.4],
						[0, 0],
					]
						.map(([dx, dy], i) =>
							row(i + 1, i ? 'LineTo' : 'MoveTo', cell('X', x + dx!) + cell('Y', y + dy!)),
						)
						.join(''),
				index,
			);
		const origin = async (flags: string) => {
			const { shape: drawn } = await draw(
				shape(
					'1',
					box(2) +
						cell('FillPattern', 254, use('dots')) +
						part(0.15, 0.25, flags, 0) +
						part(1, 1.1, '', 1),
				),
				[{ name: 'dots', flags: 4, size: 0.4, shapes: shape('5', box(0.4) + ink + rectangle) }],
			);
			// The first section with a fill carries the repeats of all of them.
			const [x, y] = drawn.geometry
				.find(({ pattern }) => pattern)!
				.pattern!.fill![0]!.path.match(/[\d.]+/g)!
				.map(Number);
			return [((x! + 1e-6) % 0.4).toFixed(2), ((y! + 1e-6) % 0.4).toFixed(2)];
		};
		expect(await origin('')).toEqual(['0.15', '0.25']);
		// One without a fill counts, a hidden one does not.
		expect(await origin(cell('NoFill', 1))).toEqual(['0.15', '0.25']);
		expect(await origin(cell('NoShow', 1))).toEqual(['0.20', '0.30']);
	});
	it('keeps the plain paint where a master only holds a picture, and nothing where it is empty', async () => {
		const image = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
		const picture = shape(
			'5',
			box(0.4) +
				cell('LinePattern', 0) +
				'<ForeignData ForeignType="Bitmap" CompressionType="DIB"><Rel r:id="rId1"/></ForeignData>',
			'Type="Foreign"',
		);
		const filled = shape('1', box(1) + cell('FillPattern', 254, use('it')) + rectangle);
		const only = await draw(filled, [{ name: 'it', flags: 4, shapes: picture }], '', (zip) => {
			zip.file('visio/media/image1.bmp', bmpPicture());
			zip.file(
				'visio/masters/_rels/master1.xml.rels',
				relations(
					relation('rId1', 'image', '../media/image1.bmp').replace(
						/Type="[^"]*"/,
						`Type="${image}"`,
					),
				),
			);
		});
		expect(only.pattern).toBeUndefined();
		expect(only.notices[0]!.message).toBe(
			'A custom fill pattern is not drawn: its master only holds a picture; the foreground color is shown.',
		);
		const blank = shape(
			'5',
			box(0.4) + cell('LinePattern', 0) + cell('FillPattern', 0) + rectangle,
		);
		const empty = await draw(filled, [{ name: 'it', flags: 4, shapes: blank }]);
		expect([empty.pattern, empty.notices]).toEqual([{ fill: [] }, []]);
		const bare = await draw(filled, [{ name: 'it', flags: 4, shapes: '' }]);
		expect(bare.pattern).toBeUndefined();
		expect(bare.notices[0]!.message).toContain('its master is empty');
	});
	it('leaves a shape turned in 3-D as it was, with a notice', async () => {
		const { pattern, notices } = await draw(
			line(1, cell('LinePattern', 254, use('dots')) + cell('RotationXAngle', 0.5)),
			[{ name: 'dots', flags: 1 }],
		);
		expect(pattern).toBeUndefined();
		expect(notices[0]!.message).toContain('3-D rotation');
	});
	it.each(['', 0, 1, 2])('leaves out the geometry of a group (DisplayMode %j)', async (mode) => {
		// Visio 16 paints only the members, for a line, a fill and a line end alike.
		const own = cell('FillForegnd', '#ffc800') + cell('LinePattern', 0);
		const member = shape('6', box(0.1) + cell('FillForegnd', '#ff0000') + rectangle);
		const group = shape(
			'5',
			box(0.4) +
				own +
				(mode === '' ? '' : cell('DisplayMode', mode)) +
				rectangle +
				`<Shapes>${member}</Shapes>`,
			'Type="Group"',
		);
		const { pattern } = await draw(
			shape('1', box(1) + cell('FillPattern', 254, use('group')) + rectangle),
			[{ name: 'group', flags: 4, shapes: group }],
		);
		expect(pattern!.fill!.map(({ style }) => style.fill)).toEqual(['#ff0000']);
	});
	it('leaves the members of a group turned in 3-D as they were, with a notice', async () => {
		const member = shape('2', box(1) + cell('FillPattern', 254, use('dots')) + rectangle);
		const group = (cells: string) =>
			shape('1', box(1) + cells + rectangle + `<Shapes>${member}</Shapes>`, 'Type="Group"');
		const read = async (cells: string) => {
			const drawn = await draw(group(cells), [{ name: 'dots', flags: 4 }]);
			return { ...drawn, pattern: drawn.shape.children[0]!.geometry[0]!.pattern };
		};
		expect((await read('')).pattern).toBeDefined();
		const turned = await read(cell('RotationXAngle', 0.5));
		expect(turned.pattern).toBeUndefined();
		expect(turned.notices[0]).toMatchObject({
			shapeId: '2',
			message: expect.stringContaining('3-D rotation'),
		});
	});
	it('keeps the pattern of an edited shape', async () => {
		const { bytes, pattern } = await draw(
			shape('1', box(1) + cell('FillPattern', 254, use('dots')) + rectangle),
			[{ name: 'dots', flags: 4 }],
		);
		const edited = await editVsdx(bytes, [
			{ type: 'resize-shape', pageId: '0', shapeId: '1', width: 2, height: 1 },
		]);
		const [after] = (await parseVsdx(edited.bytes)).pages[0]!.shapes;
		const outline = after!.geometry[0]!.pattern!.fill![0]!.path;
		expect(outline.match(/m/gi)!.length).toBe(2 * pattern!.fill![0]!.path.match(/m/gi)!.length);
		expect(edited.changedParts).not.toContain('visio/masters/masters.xml');
	});
	it('adds nothing to a drawing without custom patterns', async () => {
		const { pattern, notices } = await draw(line(1, ''), [{ name: 'dots', flags: 1 }]);
		expect([pattern, notices]).toEqual([undefined, []]);
	});
});
