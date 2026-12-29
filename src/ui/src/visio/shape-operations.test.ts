// @vitest-environment jsdom
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { afterEach, expect, it, vi } from 'vitest';
import { cell, fixture, rectangle, shape } from '../../../core/visio/test-fixtures';
import { setupFormattingViewer } from './__fixtures__/formatting-viewer';
import { SHAPE_OPERATION_STRINGS } from './locales/shape-operations';
import type { VisioShapeDesignKind } from './ribbon-action';

afterEach(() => {
	document.body.replaceChildren();
	vi.restoreAllMocks();
});

const cells = (x: number, extra = '') =>
	`${cell('PinX', x)}${cell('PinY', 2)}${cell('Width', 1)}${cell('Height', 1)}${extra}${rectangle}`;
const chosen = (...ids: string[]) => ids.map((id) => ({ id, name: `Shape ${id}`, pageId: '0' }));

async function setup() {
	const view = await setupFormattingViewer();
	const group = `<Shape ID="4" Type="Group">${cells(8, cell('NoAlignBox', 1))}<Shapes>${shape('5', cells(0.5))}</Shapes></Shape>`;
	await view.controller.load(
		await fixture({
			document: '<DocumentSettings/>',
			pages: [
				{
					id: '0',
					contents: `<Shapes>${shape('1', cells(2))}${shape('2', cells(2.5))}${shape('3', cells(6, '<Cell N="NonPrinting" V="0" F="GUARD(0)"/>'))}${group}</Shapes>`,
				},
			],
		}),
	);
	const dialog = (name: string) =>
		view.root.querySelector<HTMLElement & { open: boolean }>(`.shape-${name}-dialog`);
	const run = (kind: VisioShapeDesignKind) =>
		view.commands.run({ type: 'shape-design', dialog: kind });
	return {
		...view,
		dialog,
		run,
		field: <T extends HTMLElement = HTMLInputElement>(name: string) =>
			view.root.querySelector<T>(`[name="${name}"]`)!,
		alert: (name: string) => dialog(name)!.querySelector('[role="alert"]')!.textContent,
		press: (name: string, button: string) =>
			view.root
				.querySelector(`[command="shape-${name}-dialog-${button}"]`)!
				.dispatchEvent(new CustomEvent('office-command')),
		ids: () => view.controller.state.document!.pages[0]!.shapes.map((item) => item.id),
	};
}

it('joins the selected shapes to one and selects it, in one undo step', async () => {
	const view = await setup();
	const menu = view.root.querySelector<HTMLElement & { disabled: boolean }>(
		'[data-menu="shape-operations"]',
	)!;
	expect(menu.disabled).toBe(true);
	view.controller.selectShapes(chosen('1', '2'));
	expect(menu.disabled).toBe(false);
	view.run('union');
	await vi.waitFor(() => expect(view.feedback.at(-1)).toBe('Made 1 shape.'));
	expect(view.ids()).toEqual(['3', '4', '6']);
	expect(view.controller.state.selectedShapes.map((item) => item.id)).toEqual(['6']);
	const made = view.controller.state.document!.pages[0]!.shapes[2]!;
	expect(made.width).toBeCloseTo(1.5);
	await view.controller.undo();
	expect(view.ids()).toEqual(['1', '2', '3', '4']);
	view.controller.selectShapes(chosen('1', '2'));
	view.run('fragment');
	await vi.waitFor(() => expect(view.feedback.at(-1)).toBe('Made 3 shapes.'));
	expect(view.controller.state.selectedShapes).toHaveLength(3);
	view.dispose();
});

it('says why an operation was refused and leaves the shapes', async () => {
	const view = await setup();
	view.controller.selectShapes(chosen('1', '3'));
	view.run('intersect');
	await vi.waitFor(() =>
		expect(view.feedback.at(-1)).toBe(
			'Nothing would be left of these shapes, so they were not changed.',
		),
	);
	expect(view.ids()).toEqual(['1', '2', '3', '4']);
	view.dispose();
});

it('asks how far Offset goes, and keeps the dialog open for a distance that is refused', async () => {
	const view = await setup();
	view.controller.selectShapes(chosen('1'));
	view.run('offset');
	await vi.waitFor(() => expect(view.dialog('offset')?.open).toBe(true));
	const distance = view.field('distance');
	distance.value = '0';
	view.press('offset', 'ok');
	expect(view.alert('offset')).toBe('Type a distance above 0 and up to 1000 inches.');
	distance.value = '0.6';
	view.press('offset', 'ok');
	await vi.waitFor(() =>
		expect(view.alert('offset')).toBe(
			'The distance is too large for one of the outlines. Choose a smaller one.',
		),
	);
	expect(view.dialog('offset')!.open).toBe(true);
	distance.value = '0.25';
	distance.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter' }));
	await vi.waitFor(() => expect(view.dialog('offset')!.open).toBe(false));
	// Visio keeps the shape and puts an outline on either side of it.
	expect(view.ids()).toEqual(['1', '2', '3', '4', '6', '7']);
	expect(view.controller.state.selectedShapes.map((item) => item.id)).toEqual(['6', '7']);
	// It can be used again.
	view.controller.selectShapes(chosen('2'));
	view.run('offset');
	await vi.waitFor(() => expect(view.dialog('offset')!.open).toBe(true));
	view.press('offset', 'ok');
	await vi.waitFor(() => expect(view.ids()).toHaveLength(8));
	view.dispose();
	expect(view.dialog('offset')).toBeNull();
});

it('shows the behavior of a group and saves only what was changed', async () => {
	const view = await setup();
	view.controller.selectShapes(chosen('4', '1'));
	expect(view.button('shape-behavior').disabled).toBe(true);
	view.controller.selectShapes(chosen('4'));
	view.run('behavior');
	await vi.waitFor(() => expect(view.dialog('behavior')?.open).toBe(true));
	// Shown is the opposite of the cell for handles and the alignment box.
	expect(view.field('noObjHandles').checked).toBe(true);
	expect(view.field('noAlignBox').checked).toBe(false);
	expect(view.field<HTMLSelectElement>('selectMode').value).toBe('1');
	expect(view.field('isSnapTarget').checked).toBe(true);
	const applied = vi.spyOn(view.controller, 'applyEdits');
	view.field('nonPrinting').click();
	view.field('noObjHandles').click();
	view.field<HTMLSelectElement>('displayMode').value = '0';
	view.press('behavior', 'ok');
	await vi.waitFor(() => expect(view.feedback.at(-1)).toBe('Changed the behavior.'));
	expect(applied.mock.calls[0]![0]).toEqual([
		{
			type: 'set-shape-behavior',
			pageId: '0',
			shapeId: '4',
			behavior: { noObjHandles: 1, nonPrinting: 1, displayMode: 0 },
		},
	]);
	const group = view.controller.state.document!.pages[0]!.shapes[3]!;
	expect([group.groupDisplayMode, group.visibility?.nonPrinting]).toEqual([0, true]);
	// Opened again it shows what was saved; OK without a change makes no edit.
	view.run('behavior');
	await vi.waitFor(() => expect(view.dialog('behavior')?.open).toBe(true));
	expect(view.field('noObjHandles').checked).toBe(false);
	view.press('behavior', 'ok');
	expect(view.dialog('behavior')!.open).toBe(false);
	expect(applied).toHaveBeenCalledTimes(1);
	view.dispose();
});

it('hides the group settings of a plain shape and says why a guarded cell is refused', async () => {
	const view = await setup();
	view.controller.selectShapes(chosen('3'));
	view.run('behavior');
	await vi.waitFor(() => expect(view.dialog('behavior')?.open).toBe(true));
	expect(view.field('selectMode').closest('fieldset')!.hidden).toBe(true);
	expect(view.field('resizeMode').closest('[hidden]')).toBeNull();
	view.field('nonPrinting').click();
	view.press('behavior', 'ok');
	await vi.waitFor(() => expect(view.alert('behavior')).toMatch(/^NonPrinting is protected/));
	// Another drawing closes the dialog.
	await view.controller.load(await fixture({ pages: [{ id: '0', contents: '<Shapes/>' }] }));
	expect(view.dialog('behavior')!.open).toBe(false);
	view.dispose();
});

it('has the same texts in every language, and one for each refusal of an operation', () => {
	const lists = Object.values(SHAPE_OPERATION_STRINGS).map((texts) => Object.keys(texts).sort());
	for (const list of lists) expect(list).toEqual(lists[0]);
	for (const texts of Object.values(SHAPE_OPERATION_STRINGS))
		expect(texts['Made {count} shapes.']).toContain('{count}');
	// Each refusal the core words for its reader.
	const refusals = ['edit-operation', 'operation-outlines'].flatMap((name) =>
		[
			...readFileSync(
				resolve(import.meta.dirname, `../../../core/visio/${name}.ts`),
				'utf8',
			).matchAll(
				/'([A-Z][^'\n]* (?:operation|shapes?|outlines|first|exactly|changed|point|one|page)\.)'/g,
			),
		].map((match) => match[1]!),
	);
	expect(refusals.length).toBeGreaterThan(6);
	for (const text of refusals) expect(lists[0]).toContain(text);
});
