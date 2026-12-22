import { expect, it, vi } from 'vitest';
import { createWorkbook, pictureAnchorAt } from 'ooxml-core/xlsx';
import { drawingFormatCommands, formatTabContext } from './drawing-format';
import { createTestContext } from './test-support';

it('limits formatting to a supported selection on an editable sheet', async () => {
	const ctx = createTestContext();
	ctx.commands.registerAll(drawingFormatCommands());
	const session = ctx.session()!;
	const anchor = pictureAnchorAt({ row: 1, col: 1 }, 100, 50);
	const shape = session.addShape(0, anchor, { kind: 'preset', preset: 'rect', name: 'Box' });
	session.addImage(0, Uint8Array.of(0), 'image/png', anchor, 'Logo');
	expect(formatTabContext(ctx, 'shape')).toBe(false);
	ctx.selection.set({ drawing: shape });
	expect(formatTabContext(ctx, 'shape')).toBe(true);
	expect(ctx.commands.isEnabled('drawing.edit-shape')).toBe(true);
	expect(ctx.commands.isEnabled('drawing.word-art-style')).toBe(false);
	expect(ctx.commands.isEnabled('picture.crop')).toBe(false);
	expect(await ctx.commands.run('drawing.edit-shape', 'hexagon')).toBe(true);
	expect(session.workbook.sheets[0]?.drawings[shape]).toMatchObject({
		shape: { geometry: 'hexagon' },
	});
	expect(session.undo()).toBe(true);
	expect(session.workbook.sheets[0]?.drawings[shape]).toMatchObject({
		shape: { geometry: 'rect' },
	});

	ctx.selection.set({ drawing: 1 });
	expect(formatTabContext(ctx, 'picture')).toBe(true);
	expect(ctx.commands.isEnabled('picture.artistic-effects')).toBe(false);
	expect(ctx.commands.isEnabled('picture.corrections')).toBe(true);
	ctx.setReadOnly(true);
	expect(ctx.commands.isEnabled('picture.corrections')).toBe(false);
	expect(ctx.commands.isEnabled('drawing.alt-text')).toBe(false);
	ctx.host.remove();
});

it('reuses native WordArt editing for style and text effects', async () => {
	const ctx = createTestContext();
	ctx.commands.registerAll(drawingFormatCommands());
	const session = ctx.session()!;
	const art = session.addWordArt(0, pictureAnchorAt({ row: 0, col: 0 }, 100, 50), {
		text: 'Sales',
		style: { fill: '000000' },
	});
	ctx.selection.set({ drawing: art });
	expect(ctx.commands.isEnabled('drawing.word-art-style')).toBe(true);
	expect(await ctx.commands.run('drawing.word-art-style', '1')).toBe(true);
	expect(await ctx.commands.run('drawing.text-effects', true)).toBe(true);
	const drawing = () => session.workbook.sheets[0]?.drawings[art];
	expect(drawing()).toMatchObject({
		shape: { wordArt: { fill: '1769A5', outline: '103D63', shadow: '404040' } },
	});
	expect(session.undo()).toBe(true);
	expect(drawing()).not.toHaveProperty('shape.wordArt.shadow');
	ctx.host.remove();
});

it('formats two selected shapes in one undo step for each command', async () => {
	const ctx = createTestContext();
	try {
		ctx.commands.registerAll(drawingFormatCommands());
		const session = ctx.session()!;
		const anchor = pictureAnchorAt({ row: 1, col: 1 }, 100, 50);
		const first = session.addShape(0, anchor, { kind: 'preset', preset: 'rect', name: 'Box' });
		const second = session.addShape(0, anchor, { kind: 'preset', preset: 'ellipse', name: 'Oval' });
		ctx.selection.set({ drawing: second, drawings: [first, second] });
		expect(ctx.commands.isEnabled('drawing.alt-text')).toBe(false);
		expect(await ctx.commands.run('drawing.shape-style', 'theme-1-2')).toBe(true);
		const drawings = () => session.workbook.sheets[0]?.drawings;
		expect(drawings()).toMatchObject([
			{ shape: { style: { fill: { color: { value: 'accent2' } } } } },
			{ shape: { style: { fill: { color: { value: 'accent2' } } } } },
		]);
		expect(await ctx.commands.run('drawing.shape-effects', true)).toBe(true);
		expect(drawings()).toMatchObject([
			{ shape: { shadow: { kind: 'outerShadow' } } },
			{ shape: { shadow: { kind: 'outerShadow' } } },
		]);
		expect(session.undo()).toBe(true);
		expect(drawings()?.[first]).not.toHaveProperty('shape.shadow');
		expect(drawings()?.[second]).not.toHaveProperty('shape.shadow');
		expect(session.undo()).toBe(true);
		expect(drawings()).toMatchObject([
			{ shape: { fill: { color: { value: 'accent1' } } } },
			{ shape: { fill: { color: { value: 'accent1' } } } },
		]);
		expect(session.redo()).toBe(true);
		expect(drawings()).toMatchObject([
			{ shape: { style: { fill: { color: { value: 'accent2' } } } } },
			{ shape: { style: { fill: { color: { value: 'accent2' } } } } },
		]);
	} finally {
		ctx.host.remove();
	}
});

it('applies the Shape Effects glow, soft edge, inner shadow and reflection picks', async () => {
	const ctx = createTestContext();
	try {
		ctx.commands.registerAll(drawingFormatCommands());
		const session = ctx.session()!;
		const anchor = pictureAnchorAt({ row: 1, col: 1 }, 100, 50);
		const shape = session.addShape(0, anchor, { kind: 'preset', preset: 'rect', name: 'Box' });
		ctx.selection.set({ drawing: shape });
		const run = (effect: string, preset: string | null) =>
			ctx.commands.run('drawing.shape-effects', { effect, preset });
		expect(await run('glow', '8:accent1')).toBe(true);
		expect(await run('softEdge', '5')).toBe(true);
		expect(await run('innerShadow', 'insideTopLeft')).toBe(true);
		expect(await run('reflection', 'halfTouching')).toBe(true);
		const kinds = () => {
			const drawing = session.workbook.sheets[0]?.drawings[shape] as
				| { shape?: { effects?: { kind: string }[] } }
				| undefined;
			return drawing?.shape?.effects?.map((effect) => effect.kind);
		};
		expect(kinds()).toEqual(['glow', 'softEdge', 'innerShadow', 'reflection']);
		expect(await run('glow', null)).toBe(true);
		expect(kinds()).toEqual(['softEdge', 'innerShadow', 'reflection']);
		expect(session.undo()).toBe(true);
		expect(kinds()).toContain('glow');
		// A malformed pick changes nothing.
		await run('bevel', 'circle');
		expect(kinds()).toHaveLength(4);
	} finally {
		ctx.host.remove();
	}
});

it('opens Text Fill on the workbook theme’s colour of a theme gradient', async () => {
	const workbook = createWorkbook();
	// Slot 4 is accent1.
	const colors = [...(workbook.theme?.colors ?? Array.from({ length: 12 }, () => '000000'))];
	colors[4] = '808080';
	workbook.theme = { ...workbook.theme, colors };
	const ctx = createTestContext(workbook);
	try {
		ctx.commands.registerAll(drawingFormatCommands());
		const session = ctx.session()!;
		const stop = (position: number, value: string) => ({
			position,
			color: { kind: 'scheme' as const, value, transforms: [] },
		});
		const stops = [stop(0, 'accent1'), stop(100000, 'accent2')];
		const art = session.addWordArt(0, pictureAnchorAt({ row: 0, col: 0 }, 100, 50), {
			text: 'Sales',
			style: { fill: '4472C4', gradient: { end: 'ED7D31', angle: 0, stops } },
		});
		ctx.selection.set({ drawing: art });
		const pending = ctx.commands.run('drawing.text-fill');
		const dialog = await vi.waitFor(() => {
			const open = ctx.root.querySelector('[data-dialog="drawing-color"]');
			expect(open).not.toBeNull();
			return open!;
		});
		expect(dialog.querySelector<HTMLInputElement>('input[type="color"]')!.value).toBe('#808080');
		dialog.querySelector<HTMLButtonElement>('button.xve-btn-primary')!.click();
		await pending;
		expect(session.workbook.sheets[0]?.drawings[art]).toMatchObject({
			shape: { wordArt: { fill: '808080' } },
		});
	} finally {
		ctx.host.remove();
	}
});
