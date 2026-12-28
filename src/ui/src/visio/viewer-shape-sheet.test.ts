// @vitest-environment jsdom
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { afterEach, expect, it, vi } from 'vitest';
import { readVisioShapeSheet } from 'ooxml-core/visio';
import { cell, fixture, rectangle, shape } from '../../../core/visio/test-fixtures';
import { setupFormattingViewer } from './__fixtures__/formatting-viewer';
import { SHAPE_SHEET_STRINGS } from './locales/shape-sheet';

afterEach(() => {
	document.body.replaceChildren();
	vi.restoreAllMocks();
});

const cells = `${cell('PinX', 2)}${cell('PinY', 2)}${cell('Width', 2)}${cell('Height', 1)}<Cell N="LocPinX" V="1" F="Width*0.5"/><Cell N="LocPinY" V="0.5" F="Height*0.5"/>${rectangle}`;

async function setup(contents = shape('1', cells)) {
	const view = await setupFormattingViewer();
	await view.controller.load(
		await fixture({
			pages: [
				{ id: '0', pageCells: cell('XGridSpacing', 0), contents: `<Shapes>${contents}</Shapes>` },
			],
		}),
	);
	const pane = () => view.root.querySelector<HTMLElement>('.shape-sheet-pane');
	const input = (name: string) =>
		pane()?.querySelector<HTMLInputElement>(`input[data-cell="${name}"]`) ?? undefined;
	const message = () => pane()!.querySelector('.shape-sheet-message')!.textContent!;
	const type = (name: string, value: string) => {
		const field = input(name)!;
		field.value = value;
		field.dispatchEvent(new Event('change', { bubbles: true }));
	};
	const show = async (target: 'shape' | 'page' | 'document') => {
		view.commands.run({ type: 'shape-sheet', target });
		await vi.waitFor(() =>
			expect(pane()!.querySelector('.shape-sheet-sections details')).not.toBeNull(),
		);
	};
	return { ...view, pane, input, message, type, show };
}

it('loads on demand, shows formulas and values, and types over a cell', async () => {
	const view = await setup();
	expect(view.pane()).toBeNull();
	view.controller.selectShape({ id: '1', name: 'Shape 1' });
	await view.show('shape');
	expect(view.input('LocPinX')!.value).toBe('Width*0.5');
	expect(view.input('Width')!.readOnly).toBe(false);
	const mode = view.pane()!.querySelector('select')!;
	mode.value = 'values';
	mode.dispatchEvent(new Event('change'));
	expect(view.input('LocPinX')!.value).toBe('1 in');
	expect(view.input('Width')!.readOnly).toBe(true);
	mode.value = 'formulas';
	mode.dispatchEvent(new Event('change'));

	view.type('Width', '4 in');
	await vi.waitFor(() => expect(view.feedback.at(-1)).toBe('Changed Width.'));
	view.commands.render(view.controller.state);
	await vi.waitFor(() => expect(view.input('Width')!.value).toBe('4 in'));
	const saved = await readVisioShapeSheet(view.controller.exportVsdx().bytes, {
		pageId: '0',
		shapeId: '1',
	});
	expect(saved.sections[0]!.cells.find((item) => item.name === 'LocPinX')!.value).toBe('2 in');
	await view.controller.undo();
	view.commands.render(view.controller.state);
	await vi.waitFor(() => expect(view.input('Width')!.value).toBe('2 in'));
	view.dispose();
	expect(view.pane()).toBeNull();
});

it('keeps what is being typed when the drawing changes meanwhile', async () => {
	const view = await setup();
	view.controller.selectShape({ id: '1', name: 'Shape 1' });
	await view.show('shape');
	const field = view.input('LocPinX')!;
	field.focus();
	field.value = 'Width*0.2';
	field.setSelectionRange(2, 5);
	// Another edit, such as a collaborator's, reaches the drawing.
	await view.controller.applyEdits([{ type: 'move-shape', pageId: '0', shapeId: '1', x: 5, y: 5 }]);
	view.commands.render(view.controller.state);
	await vi.waitFor(() => expect(view.input('PinX')!.value).toMatch(/^5/));
	const again = view.input('LocPinX')!;
	expect(again).not.toBe(field);
	expect(view.root.activeElement).toBe(again);
	expect(again.value).toBe('Width*0.2');
	expect([again.selectionStart, again.selectionEnd]).toEqual([2, 5]);
	again.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter' }));
	await vi.waitFor(() => expect(view.feedback.at(-1)).toBe('Changed LocPinX.'));
	view.commands.render(view.controller.state);
	await vi.waitFor(() => expect(view.input('LocPinX')!.value).toBe('Width*0.2'));
	expect(view.input('LocPinX')!.dataset.local).toBe('');
	view.dispose();
});

it('says why a formula is refused and puts the cell back', async () => {
	const view = await setup();
	view.controller.selectShape({ id: '1', name: 'Shape 1' });
	await view.show('shape');
	const { documentGeneration } = view.controller;
	view.type('Width', '3');
	await vi.waitFor(() => expect(view.message()).toMatch(/^Width: .*unit/));
	expect(view.input('Width')!.value).toBe('2 in');
	expect(view.controller.documentGeneration).toBe(documentGeneration);
	view.dispose();
});

it('types over a cell of the page as one undo step', async () => {
	const view = await setup();
	await view.show('page');
	expect(view.input('XGridSpacing')!.readOnly).toBe(false);
	view.type('XGridSpacing', '0.5 in');
	await vi.waitFor(() => expect(view.feedback.at(-1)).toBe('Changed XGridSpacing.'));
	view.commands.render(view.controller.state);
	await vi.waitFor(() => expect(view.input('XGridSpacing')!.value).toBe('0.5 in'));
	view.type('PageWidth', '9 in');
	await vi.waitFor(() => expect(view.message()).toMatch(/^PageWidth: .*Page Setup/));
	await view.controller.undo();
	view.commands.render(view.controller.state);
	await vi.waitFor(() => expect(view.input('XGridSpacing')!.value).toMatch(/^0(?!\.5)/));
	view.dispose();
});

it('types over a cell of a shape in a group', async () => {
	const member = `<Shape ID="2" Type="Shape">${cell('LinePattern', 1)}${cells}</Shape>`;
	const view = await setup(`<Shape ID="1" Type="Group">${cells}<Shapes>${member}</Shapes></Shape>`);
	view.controller.selectShape({ id: '2', name: 'Sheet.2' });
	await view.show('shape');
	expect(view.input('LinePattern')!.readOnly).toBe(false);
	view.type('LinePattern', '3');
	await vi.waitFor(() => expect(view.feedback.at(-1)).toBe('Changed LinePattern.'));
	view.commands.render(view.controller.state);
	await vi.waitFor(() => expect(view.input('LinePattern')!.value).toBe('3'));
	view.type('PinX', '1 in');
	await vi.waitFor(() => expect(view.message()).toMatch(/^PinX: .*on the drawing/));
	view.dispose();
});

it('closes for a drawing that is gone', async () => {
	const view = await setup();
	view.commands.run({ type: 'shape-sheet', target: 'shape' });
	expect(view.feedback.at(-1)).toMatch(/Select a shape/);
	view.commands.run({ type: 'shape-sheet', target: 'document' });
	await vi.waitFor(() => expect(view.pane()).not.toBeNull());
	await vi.waitFor(() => expect(view.message()).toMatch(/Type a formula|cannot be shown/));
	view.dispose();
	expect(view.pane()).toBeNull();
});

it('does not carry typed text over to a new shape that took the id of a deleted one', async () => {
	const view = await setup();
	const keys = { value: 'p/a' };
	view.controller.setSharedHistory({
		undo: async () => false,
		redo: async () => false,
		canUndo: () => false,
		canRedo: () => false,
		shapeKey: () => keys.value,
	});
	view.controller.selectShape({ id: '1', name: 'Shape 1' });
	await view.show('shape');
	const field = view.input('LocPinX')!;
	field.focus();
	field.value = 'Width*0.2';
	// One change of the shared drawing: the shape goes, and a new one comes with its id.
	keys.value = 'p/b';
	await view.controller.applyEdits([{ type: 'move-shape', pageId: '0', shapeId: '1', x: 5, y: 5 }]);
	view.commands.render(view.controller.state);
	expect(view.pane()!.hidden).toBe(true);
	field.dispatchEvent(new Event('change', { bubbles: true }));
	const sheet = await readVisioShapeSheet(view.controller.exportVsdx().bytes, {
		pageId: '0',
		shapeId: '1',
	});
	expect(sheet.sections[0]!.cells.find((item) => item.name === 'LocPinX')!.formula).toBe(
		'Width*0.5',
	);
	view.dispose();
});

it('closes for another drawing whose shape has the same id', async () => {
	const view = await setup();
	view.controller.selectShape({ id: '1', name: 'Shape 1' });
	await view.show('shape');
	view.input('LocPinX')!.focus();
	view.input('LocPinX')!.value = 'Width*0.2';
	await view.controller.load(
		await fixture({ pages: [{ id: '0', contents: `<Shapes>${shape('1', cells)}</Shapes>` }] }),
	);
	view.commands.render(view.controller.state);
	expect(view.pane()!.hidden).toBe(true);
	view.dispose();
});

it('says a guarded cell is guarded by its formula, not by a stencil', async () => {
	const view = await setup();
	view.controller.selectShape({ id: '1', name: 'Shape 1' });
	await view.show('shape');
	view.type('LocPinX', 'GUARD(Width*0.5)');
	await vi.waitFor(() => expect(view.feedback.at(-1)).toBe('Changed LocPinX.'));
	view.commands.render(view.controller.state);
	await vi.waitFor(() => expect(view.input('LocPinX')!.value).toBe('GUARD(Width*0.5)'));
	view.type('LocPinX', 'Width*0.2');
	await vi.waitFor(() => expect(view.message()).toMatch(/protected by its own formula/));
	expect(view.message()).not.toMatch(/stencil/);
	view.dispose();
});

it('translates the window into every language', () => {
	const [first, ...rest] = Object.values(SHAPE_SHEET_STRINGS).map((item) => Object.keys(item));
	for (const keys of rest) expect(keys).toEqual(first);
});

const press = (view: Awaited<ReturnType<typeof setup>>, label: string) =>
	[...view.pane()!.querySelectorAll('button')].find((item) => item.textContent === label)!;

it('adds a row, puts the keyboard in it, traces it and deletes it', async () => {
	const view = await setup();
	view.controller.selectShape({ id: '1', name: 'Shape 1' });
	await view.show('shape');
	expect(press(view, 'Trace cell').disabled).toBe(true);
	const name = view.pane()!.querySelector<HTMLInputElement>('.shape-sheet-line input')!;
	name.value = 'Ratio';
	press(view, 'Add row').click();
	await vi.waitFor(() => expect(view.feedback.at(-1)).toBe('Added a row.'));
	view.commands.render(view.controller.state);
	await vi.waitFor(() => expect(view.input('User.Ratio')).toBeDefined());
	expect(view.root.activeElement).toBe(view.input('User.Ratio'));

	view.type('User.Ratio', 'IF(Width>1 in,"wide","slim")');
	await vi.waitFor(() => expect(view.feedback.at(-1)).toBe('Changed User.Ratio.'));
	view.commands.render(view.controller.state);
	await vi.waitFor(() => expect(view.input('User.Ratio')!.value).toContain('wide'));
	press(view, 'Trace cell').click();
	const trace = () => view.pane()!.querySelector('.shape-sheet-trace')!;
	await vi.waitFor(() => expect(trace().textContent).toContain('User.Ratio reads: Width'));
	expect(view.input('Width')!.dataset.trace).toBe('read');
	trace().querySelector('button')!.click();
	expect(view.root.activeElement).toBe(view.input('Width'));
	press(view, 'Trace cell').click();
	await vi.waitFor(() => expect(trace().textContent).toContain('by: LocPinX'));
	expect(view.input('User.Ratio')!.dataset.trace).toBe('reader');

	// A row that another cell reads stays, and says why.
	view.input('User.Ratio')!.focus();
	press(view, 'Delete row').click();
	await vi.waitFor(() => expect(view.feedback.at(-1)).toBe('Deleted the row.'));
	view.commands.render(view.controller.state);
	await vi.waitFor(() => expect(view.input('User.Ratio')).toBeUndefined());
});

it('edits the sheet of the drawing and shows styles and masters read only', async () => {
	const bytes = readFileSync(
		resolve(import.meta.dirname, '../../../core/visio/__fixtures__/sheet-values-original.vsdx'),
	);
	const view = await setup();
	await view.controller.load(new Uint8Array(bytes));
	await view.show('document');
	expect(view.input('User.Level')!.readOnly).toBe(false);
	view.type('User.Level', '5');
	await vi.waitFor(() => expect(view.feedback.at(-1)).toBe('Changed User.Level.'));
	view.commands.render(view.controller.state);
	const options = [...view.pane()!.querySelectorAll('.shape-sheet-line option')];
	expect(options.filter((item) => (item as HTMLOptionElement).disabled)).toHaveLength(2);

	const others = view.pane()!.querySelector<HTMLDetailsElement>('.shape-sheet-others')!;
	others.open = true;
	others.dispatchEvent(new Event('toggle'));
	const list = others.querySelector('select')!;
	await vi.waitFor(() => expect(list.options.length).toBeGreaterThan(3));
	list.selectedIndex = list.options.length - 1;
	list.dispatchEvent(new Event('change'));
	press(view, 'Show').click();
	await vi.waitFor(() => expect(view.input('User.Note')).toBeDefined());
	expect(view.pane()!.querySelector('.pane-heading')!.textContent).toContain('Card, ');
	expect(view.input('User.Note')!.readOnly).toBe(true);
	expect(view.message()).toBe('Read only.');
	expect(view.pane()!.querySelector<HTMLElement>('.shape-sheet-line')!.hidden).toBe(true);
});
