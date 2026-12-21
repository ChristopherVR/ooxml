// @vitest-environment jsdom
// The focus sink's label follows the model. The sink (the hidden input whose aria-label a screen
// reader speaks for the active cell) kept the old value for as long as the grid took to settle after
// a model change (a collaborator's edit under an unchanged selection), so a screen reader read a
// stale value. The label is refreshed with the model change itself, without a new announcement, and
// never while the cell is being edited.
import { createWorkbook, putCell } from 'ooxml-core/xlsx';
import { afterEach, describe, expect, it } from 'vitest';
import { mountGrid } from './index';
import { createTestContext } from './test-context';

let dispose: (() => void) | undefined;
afterEach(() => {
	dispose?.();
	dispose = undefined;
	document.body.replaceChildren();
});

const frame = () => new Promise((resolve) => setTimeout(resolve, 40));

async function setup() {
	const wb = createWorkbook();
	putCell(wb.sheets[0]!, 0, 0, { value: 'Quarter' });
	const ctx = createTestContext(wb);
	const container = document.createElement('div');
	ctx.root.append(container);
	dispose = mountGrid(ctx, container);
	await frame();
	const sink = ctx.root.querySelector<HTMLTextAreaElement>('.xg-cell-field textarea')!;
	const live = ctx.root.querySelector<HTMLElement>('.xg-live')!;
	return { ctx, sink, live };
}

describe('the sink label after a model change', () => {
	it('names the new value as soon as the model changes under an unchanged selection', async () => {
		const { ctx, sink } = await setup();
		expect(sink.getAttribute('aria-label')).toBe('A1, Quarter');
		ctx.session()!.setCellValue(0, 0, 0, 'Year');
		expect(sink.getAttribute('aria-label')).toBe('A1, Year');
	});

	it('does not announce the change', async () => {
		const { ctx, live } = await setup();
		// Let the announcement of the opening selection finish first.
		await new Promise((resolve) => setTimeout(resolve, 250));
		const before = live.textContent;
		expect(before).toBe('A1, Quarter');
		ctx.session()!.setCellValue(0, 0, 0, 'Year');
		await new Promise((resolve) => setTimeout(resolve, 250));
		expect(live.textContent).toBe(before);
	});

	it('leaves the label alone while the cell is being edited', async () => {
		const { ctx, sink } = await setup();
		sink.value = 'typing';
		sink.setSelectionRange(6, 6);
		sink.dispatchEvent(new Event('input', { bubbles: true }));
		expect(ctx.grid()?.isEditing()).toBe(true);
		const label = sink.getAttribute('aria-label');
		ctx.session()!.setCellValue(0, 1, 0, 'elsewhere');
		expect(sink.getAttribute('aria-label')).toBe(label);
	});
});
