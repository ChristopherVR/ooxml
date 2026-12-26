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
			document: '<DocumentSettings/>',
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

it('saves the texts of the Shape Name dialog with the name in one undo step', async () => {
	const view = await setup();
	view.controller.selectShapes([one]);
	await view.show('name');
	const field = (name: string) =>
		view.root.querySelector<HTMLInputElement>(`.shape-name-dialog [name="shape-${name}"]`)!;
	field('name').value = 'Pump';
	field('data1').value = 'first\nsecond';
	field('copyright').value = '(c) me';
	expect(field('copyright').readOnly).toBe(false);
	view.press('name', 'ok');
	await vi.waitFor(() => expect(view.feedback.at(-1)).toBe('Renamed the shape.'));
	const shape = () => view.controller.state.document!.pages[0]!.shapes[0]!;
	expect(shape()).toMatchObject({
		name: 'Pump',
		special: { data1: 'first\nsecond', copyright: '(c) me' },
	});
	await view.show('name');
	expect(field('data1').value).toBe('first\nsecond');
	expect(field('copyright').readOnly).toBe(true);
	field('data1').value = '';
	view.press('name', 'ok');
	await vi.waitFor(() => expect(view.feedback.at(-1)).toBe('Updated the shape information.'));
	expect(shape().special).toEqual({ copyright: '(c) me' });
	await view.controller.undo();
	await view.controller.undo();
	expect(shape().special).toBeUndefined();
	view.dispose();
});

it('shows and edits the shape language in Shape Name, alone or with the name in one undo step', async () => {
	const view = await setup();
	await view.controller.load(
		await fixture({
			document: '<DocumentSettings/>',
			pages: [
				{
					id: '0',
					contents: `<Shapes>${shape('1', `${cells(2)}<Text>Pump</Text>`)}</Shapes>`,
				},
			],
		}),
	);
	view.controller.selectShapes([one]);
	const target = () => view.controller.state.document!.pages[0]!.shapes[0]!;
	const select = () =>
		view.root.querySelector<HTMLSelectElement>('.shape-name-dialog [name="shape-language"]')!;
	const nameInput = () =>
		view.root.querySelector<HTMLInputElement>('.shape-name-dialog [name="shape-name"]')!;

	await view.show('name');
	expect(select().value).toBe('0');
	// Change only the language.
	select().value = '1036';
	view.press('name', 'ok');
	await vi.waitFor(() => expect(view.feedback.at(-1)).toBe('Updated the shape information.'));
	expect(target().text.runs[0]!.language).toBe(1036);

	// Reopen: pre-selects the shape's current language; change both name and language in one batch.
	await view.show('name');
	expect(select().value).toBe('1036');
	nameInput().value = 'Valve';
	select().value = '1031';
	view.press('name', 'ok');
	await vi.waitFor(() => expect(view.feedback.at(-1)).toBe('Renamed the shape.'));
	expect(target().name).toBe('Valve');
	expect(target().text.runs[0]!.language).toBe(1031);

	// One undo reverts both the rename and the language change together.
	await view.controller.undo();
	expect(target().name).toBe('Shape 1');
	expect(target().text.runs[0]!.language).toBe(1036);

	// Second undo reverts the initial language edit.
	await view.controller.undo();
	expect(target().text.runs[0]!.language).toBeUndefined();
	view.dispose();
});

it('has every text in every language', () => {
	const keys = Object.keys(SHAPE_DESIGN_STRINGS.de).sort();
	for (const label of Object.values(VISIO_LOCK_LABELS)) expect(keys).toContain(label);
	for (const strings of Object.values(SHAPE_DESIGN_STRINGS))
		expect(Object.keys(strings).sort()).toEqual(keys);
});

it('protects the drawing so that a shape locked against selection cannot be selected', async () => {
	const view = await setup();
	view.controller.selectShapes([one]);
	await view.controller.applyEdits([
		{ type: 'set-shape-protection', pageId: '0', shapeId: '1', locks: { select: true } },
	]);
	view.controller.selectShapes([one]);
	expect(view.controller.state.selectedShapes).toHaveLength(1);
	expect(view.button('document-protection').disabled).toBe(false);
	view.commands.run({ type: 'shape-design', dialog: 'document' });
	const dialog = () =>
		view.root.querySelector<HTMLElement & { open: boolean }>('.document-protection-dialog');
	await vi.waitFor(() => expect(dialog()?.open).toBe(true));
	view.root.querySelector<HTMLInputElement>('input[name="protect-shapes"]')!.click();
	view.root
		.querySelector('[command="document-protection-dialog-ok"]')!
		.dispatchEvent(new CustomEvent('office-command'));
	await vi.waitFor(() => expect(view.feedback.at(-1)).toBe('Protection changed.'));
	expect(view.controller.state.document!.protection).toEqual({ shapes: true });
	expect(view.controller.state.selectedShapes).toEqual([]);
	view.controller.selectShapes([one]);
	expect(view.controller.state.selectedShapes).toEqual([]);
	view.controller.selectAll();
	expect(view.controller.state.selectedShapes.map((shape) => shape.id)).toEqual(['2']);
	await view.controller.undo();
	view.controller.selectAll();
	expect(view.controller.state.selectedShapes.map((shape) => shape.id)).toEqual(['1', '2']);
	view.dispose();
});

it('refuses to change a protected background page and says so', async () => {
	const view = await setup();
	await view.controller.load(
		await fixture({
			document: '<DocumentSettings/>',
			pages: [
				{ id: '0', contents: `<Shapes>${shape('1', cells(2))}</Shapes>` },
				{
					id: '5',
					attributes: 'Background="1"',
					contents: `<Shapes>${shape('1', cells(2))}</Shapes>`,
				},
			],
		}),
	);
	const background = view.controller.state.document!.pages.find((page) => page.isBackground)!;
	await view.controller.applyEdits([{ type: 'set-document-protection', backgrounds: true }]);
	const remove = { type: 'delete-shape', shapeId: '1' } as const;
	await expect(view.controller.applyEdits([{ ...remove, pageId: background.id }])).rejects.toThrow(
		'Protect Document protects the background pages of this drawing.',
	);
	await view.controller.applyEdits([{ ...remove, pageId: '0' }]);
	expect(view.controller.state.document!.pages[0]!.shapes).toEqual([]);
	view.dispose();
});
