import { expect, it, vi } from 'vitest';
import { createWorkbook, pictureAnchorAt } from 'ooxml-core/xlsx';
import type { OfficeUiColorGrid } from '../../form/color-grid';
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

it('sets Text Fill to a theme colour, and leaves the fill alone when none is picked', async () => {
	const workbook = createWorkbook();
	// Slot 4 is accent1.
	const colors = [...(workbook.theme?.colors ?? Array.from({ length: 12 }, () => '000000'))];
	colors[4] = '808080';
	workbook.theme = { ...workbook.theme, colors };
	const ctx = createTestContext(workbook);
	try {
		ctx.commands.registerAll(drawingFormatCommands());
		const session = ctx.session()!;
		const scheme = (value: string, transforms: { name: string; value: string }[] = []) => ({
			kind: 'scheme' as const,
			value,
			transforms,
		});
		const stops = [
			{ position: 0, color: scheme('accent1') },
			{ position: 100000, color: scheme('accent2') },
		];
		const gradient = { end: 'ED7D31', angle: 0, stops };
		const art = session.addWordArt(0, pictureAnchorAt({ row: 0, col: 0 }, 100, 50), {
			text: 'Sales',
			style: { fill: '4472C4', outline: '103D63', gradient },
		});
		ctx.selection.set({ drawing: art });
		const style = () => {
			const drawing = session.workbook.sheets[0]?.drawings[art];
			return drawing?.kind === 'unsupported' ? drawing.shape?.wordArt : undefined;
		};
		const open = async () => {
			const pending = ctx.commands.run('drawing.text-fill');
			const dialog = await vi.waitFor(() => {
				const found = ctx.root.querySelector('[data-dialog="drawing-color"]');
				expect(found).not.toBeNull();
				return found!;
			});
			const grid = dialog.querySelector<OfficeUiColorGrid>('office-ui-color-grid')!;
			const confirm = async () => {
				dialog.querySelector<HTMLButtonElement>('button.xve-btn-primary')!.click();
				await pending;
			};
			return { grid, confirm };
		};
		const first = await open();
		// The workbook's own accent, not the Office theme's.
		expect(first.grid.value).toBe('#808080');
		await first.confirm();
		expect(style()).toMatchObject({ gradient });

		const second = await open();
		second.grid.dispatchEvent(
			new CustomEvent('office-color-pick', {
				detail: {
					color: '#404040',
					source: 'theme',
					label: 'Accent 1',
					theme: { column: 4, variant: { kind: 'darker', percent: 50 } },
				},
			}),
		);
		await second.confirm();
		expect(style()).toEqual({
			fill: '404040',
			fillColor: scheme('accent1', [{ name: 'lumMod', value: '50000' }]),
			outline: '103D63',
		});
		expect(session.undo()).toBe(true);
		expect(style()).toMatchObject({ gradient });
	} finally {
		ctx.host.remove();
	}
});
