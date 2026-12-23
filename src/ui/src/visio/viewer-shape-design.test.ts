// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import { cell, fixture, rectangle, shape } from '../../../core/visio/test-fixtures';
import { setupFormattingViewer } from './__fixtures__/formatting-viewer';
import { SHAPE_DESIGN_STRINGS, VISIO_LOCK_LABELS } from './locales/shape-design';

afterEach(() => {
	document.body.replaceChildren();
	vi.restoreAllMocks();
});

const cells = (x: number, extra = '') =>
	`${cell('PinX', x)}${cell('PinY', 2)}${cell('Width', 1)}${cell('Height', 1)}${extra}${rectangle}`;
const one = { id: '1', name: 'Shape 1' };
const two = { id: '2', name: 'Shape 2' };

async function setup() {
	const view = await setupFormattingViewer();
	await view.controller.load(
		await fixture({
			pages: [
				{
					id: '0',
					contents: `<Shapes>${shape('1', cells(2, cell('LockWidth', 1)))}${shape('2', cells(4, '<Cell N="LockHeight" V="1" F="GUARD(1)"/>'))}</Shapes>`,
				},
			],
		}),
	);
	const dialog = (name: string) =>
		view.root.querySelector<HTMLElement & { open: boolean }>(`.shape-${name}-dialog`);
	const box = (lock: string) =>
		view.root.querySelector<HTMLInputElement>(`input[name="lock-${lock}"]`)!;
	const press = (name: string, button: string) =>
		view.root
			.querySelector(`[command="shape-${name}-dialog-${button}"]`)!
			.dispatchEvent(new CustomEvent('office-command'));
	const show = async (kind: 'name' | 'protection') => {
		view.commands.run({ type: 'shape-design', dialog: kind });
		await vi.waitFor(() => expect(dialog(kind)?.open).toBe(true));
	};
	const locks = () => view.controller.state.document!.pages[0]!.shapes.map((item) => item.locks);
	return { ...view, dialog, box, press, show, locks };
}

it('needs a shape: one for its name, one or more for protection', async () => {
	const view = await setup();
	expect(view.button('shape-name').disabled).toBe(true);
	expect(view.button('shape-protection').disabled).toBe(true);
	view.controller.selectShapes([one, two]);
	expect(view.button('shape-name').disabled).toBe(true);
	expect(view.button('shape-protection').disabled).toBe(false);
	view.controller.selectShapes([one]);
	expect(view.button('shape-name').disabled).toBe(false);
	view.dispose();
});

it('protects every selected shape in one undo step and leaves undecided boxes alone', async () => {
	const view = await setup();
	view.controller.selectShapes([one, two]);
	await view.show('protection');
	expect([view.box('width').indeterminate, view.box('text').indeterminate]).toEqual([true, false]);
	view.box('text').click();
	view.press('protection', 'ok');
	await vi.waitFor(() => expect(view.feedback.at(-1)).toBe('Protection changed.'));
	expect(view.locks()).toEqual([
		{ width: true, text: true },
		{ height: true, text: true },
	]);
	expect(view.dialog('protection')!.open).toBe(false);
	await view.controller.undo();
	expect(view.locks()).toEqual([{ width: true }, { height: true }]);
	view.dispose();
});

it('says why a guarded lock is refused and changes nothing', async () => {
	const view = await setup();
	view.controller.selectShapes([one, two]);
	await view.show('protection');
	view.root.querySelectorAll<HTMLElement>('.shape-protection-sets button')[1]!.click();
	view.press('protection', 'ok');
	const alert = () => view.dialog('protection')!.querySelector('[role="alert"]')!.textContent;
	await vi.waitFor(() => expect(alert()).toMatch(/^LockHeight is protected/));
	expect(view.dialog('protection')!.open).toBe(true);
	expect(view.locks()).toEqual([{ width: true }, { height: true }]);
	view.dispose();
});

it('renames the selected shape and keeps the dialog open for a name that is refused', async () => {
	const view = await setup();
	view.controller.selectShapes([one]);
	await view.show('name');
	const input = view.root.querySelector<HTMLInputElement>('input[name="shape-name"]')!;
	expect(input.value).toBe('Sheet.1');
	input.value = '{x';
	view.press('name', 'ok');
	await vi.waitFor(() =>
		expect(view.dialog('name')!.querySelector('[role="alert"]')!.textContent).toBe(
			'A shape name cannot start with {.',
		),
	);
	input.value = 'Pump';
	input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter' }));
	await vi.waitFor(() => expect(view.feedback.at(-1)).toBe('Renamed the shape.'));
	expect(view.controller.state.document!.pages[0]!.shapes[0]!.name).toBe('Pump');
	view.dispose();
	expect(view.dialog('name')).toBeNull();
});

it('has every text in every language', () => {
	const keys = Object.keys(SHAPE_DESIGN_STRINGS.de).sort();
	for (const label of Object.values(VISIO_LOCK_LABELS)) expect(keys).toContain(label);
	for (const strings of Object.values(SHAPE_DESIGN_STRINGS))
		expect(Object.keys(strings).sort()).toEqual(keys);
});
