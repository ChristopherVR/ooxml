// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import { pictureAnchorAt, shapeEquationTargets } from 'ooxml-core/xlsx';
import { latexToOmmlXml } from 'ooxml-core/math';
import { installCommands } from './index';
import { createTestContext } from './test-support';

afterEach(() => document.body.replaceChildren());

it('lists the equations in a selected group and scopes edits to the Selection Pane child', async () => {
	const ctx = createTestContext();
	const stop = installCommands(ctx);
	try {
		const edit = ctx.session()!;
		for (const [i, fallback] of ['a^2', 'b^2'].entries())
			edit.addShape(0, pictureAnchorAt({ row: i * 4, col: 1 }, 130, 48), {
				kind: 'equation',
				name: `Box ${i + 1}`,
				equation: { omml: latexToOmmlXml(fallback, true)!, fallback },
			});
		edit.addShape(0, pictureAnchorAt({ row: 9, col: 1 }, 80, 50), {
			kind: 'preset',
			preset: 'rect',
			name: 'Other',
		});
		const drawing = edit.groupDrawings(0, [0, 1, 2], 'Grouped')!;
		ctx.selection.set({ drawing, groupChild: [2] });
		expect(ctx.commands.isEnabled('drawing.edit-equation')).toBe(false);
		ctx.selection.set({ drawing, groupChild: undefined });
		expect(ctx.commands.isEnabled('drawing.edit-equation')).toBe(true);
		const pending = ctx.commands.run('drawing.edit-equation');
		const dialog = await vi.waitFor(() => {
			const element = ctx.root.querySelector('[data-dialog="equation"]');
			expect(element).not.toBeNull();
			return element!;
		});
		const select = dialog.querySelector('select')!;
		expect([...select.options].map((option) => option.textContent)).toEqual([
			'1. Box 1 a^2',
			'2. Box 2 b^2',
		]);
		select.value = '1';
		select.dispatchEvent(new Event('change'));
		const input = dialog.querySelector('textarea')!;
		expect(input.value).toContain('b');
		input.value = 'c^3';
		input.dispatchEvent(new Event('input'));
		dialog.querySelector<HTMLButtonElement>('button.xve-btn-primary')!.click();
		expect(await pending).toBe(true);
		const group = edit.workbook.sheets[0]!.drawings[drawing];
		if (group?.kind !== 'unsupported' || !group.shape) throw new Error('Missing group');
		expect(shapeEquationTargets(group.shape).map(({ equation }) => equation.fallback)).toEqual([
			'a^2',
			'c^3',
		]);
		ctx.selection.set({ drawing, groupChild: [1] });
		expect(ctx.commands.isEnabled('drawing.edit-equation')).toBe(true);
		ctx.setReadOnly(true);
		expect(ctx.commands.isEnabled('drawing.edit-equation')).toBe(false);
	} finally {
		stop();
	}
});

it('validates equation input and edits a selected equation through the shared dialog', async () => {
	const ctx = createTestContext();
	const stop = installCommands(ctx);
	try {
		expect(ctx.commands.isEnabled('drawing.edit-equation')).toBe(false);
		async function edit(command: string, latex: string, previous?: RegExp) {
			const pending = ctx.commands.run(command);
			const dialog = await vi.waitFor(() => {
				const open = ctx.root.querySelector('[data-dialog="equation"]');
				expect(open).not.toBeNull();
				return open!;
			});
			const input = dialog.querySelector('textarea')!;
			if (previous) expect(input.value).toMatch(previous);
			const confirm = dialog.querySelector<HTMLButtonElement>('button.xve-btn-primary')!;
			input.value = '}';
			input.dispatchEvent(new Event('input'));
			expect(confirm.disabled).toBe(true);
			input.value = latex;
			input.dispatchEvent(new Event('input'));
			expect(confirm.disabled).toBe(false);
			confirm.click();
			expect(await pending).toBe(true);
		}
		await edit('insert.equation', '\\frac{x}{2}');
		expect(ctx.commands.isEnabled('drawing.edit-equation')).toBe(true);
		await edit('drawing.edit-equation', '\\sqrt{2}', /frac/);
		const drawings = ctx.workbook()?.sheets[0]?.drawings;
		expect(drawings).toHaveLength(1);
		expect(drawings?.[0]).toMatchObject({
			shape: { equationParagraphs: [[{ fallback: '\\sqrt{2}' }]] },
		});
	} finally {
		stop();
	}
});
