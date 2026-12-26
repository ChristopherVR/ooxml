import { describe, expect, it } from 'vitest';
import { editVsdx } from './edit';
import type { VisioShape } from './model';
import { parseVsdx } from './parser';
import { cell, fixture, rectangle, shape, straightLine } from './test-fixtures';

const box = (width: number, height = width) =>
	cell('PinX', width / 2) +
	cell('PinY', height / 2) +
	cell('Width', width) +
	cell('Height', height);
const use = (name: string) => `USE(&quot;${name}&quot;)`;
const line = (length: number, cells: string) =>
	shape('1', box(length, 0) + cell('LineWeight', 0.1) + cells + straightLine(length));
const ink = cell('FillForegnd', '#000000') + cell('FillPattern', 1) + cell('LinePattern', 0);

/** A drawing with one shape and pattern masters of one box each, in the size and cells given. */
async function draw(
	contents: string,
	masters: { name: string; flags: number | string; shapes?: string; size?: number }[],
	pageCells = '',
) {
	const bytes = await fixture({
		pages: [{ id: '0', contents: `<Shapes>${contents}</Shapes>`, pageCells }],
		masters: masters.map(({ name, flags, shapes, size = 0.2 }, index) => ({
			id: String(index + 1),
			attributes: `Name="${name}" NameU="${name}" MasterType="2" PatternFlags="${flags}" Hidden="1"`,
			sheet: cell('PageWidth', 2) + cell('PageHeight', 2),
			shapes: shapes ?? shape('5', box(size) + ink + rectangle),
		})),
	});
	const model = await parseVsdx(bytes);
	const first = model.pages[0]!.shapes[0]! as VisioShape;
	const notices = model.diagnostics
		.filter(({ message }) => /custom/i.test(message))
		.map(({ code, message, shapeId }) => ({ code, message, shapeId }));
	return { bytes, model, shape: first, pattern: first.geometry[0]!.pattern, notices };
}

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
		['chooses between names', `IF(1,${use('dots')},${use('fill')})`, 'does not name one master'],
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
	it('leaves a shape turned in 3-D as it was, with a notice', async () => {
		const { pattern, notices } = await draw(
			line(1, cell('LinePattern', 254, use('dots')) + cell('RotationXAngle', 0.5)),
			[{ name: 'dots', flags: 1 }],
		);
		expect(pattern).toBeUndefined();
		expect(notices[0]!.message).toContain('3-D rotation');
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
