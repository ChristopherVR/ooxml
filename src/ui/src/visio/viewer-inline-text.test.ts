import { afterEach, expect, it, vi } from 'vitest';
import { pointerViewer } from './__fixtures__/pointer-viewer';
import { ViewerFormatting } from './viewer-formatting';
import { ViewerInlineText } from './viewer-inline-text';

afterEach(() => {
	document.body.replaceChildren();
	vi.unstubAllGlobals();
});
async function setup(source = true) {
	const ui = await pointerViewer(false, source);
	const messages: string[] = [];
	const editor = new ViewerInlineText(ui.viewport, ui.controller, (message) =>
		messages.push(message),
	);
	const dispose = editor.wire();
	const unsubscribe = ui.controller.subscribe((state) => editor.render(state));
	const key = (init: KeyboardEventInit) =>
		editor.input.dispatchEvent(
			new KeyboardEvent('keydown', { bubbles: true, cancelable: true, ...init }),
		);
	const text = (id = '1') =>
		ui.controller.state.document!.pages[0]!.shapes.find((shape) => shape.id === id)!.text.plainText;
	return {
		ui,
		editor,
		messages,
		key,
		text,
		end() {
			unsubscribe();
			dispose();
			ui.dispose();
		},
	};
}

it('edits the selected shape in place and saves one undoable edit on Escape', async () => {
	const view = await setup();
	view.ui.select(['1']);
	expect(view.editor.start()).toBe(true);
	const input = view.editor.input;
	expect(input.isConnected && !input.hidden).toBe(true);
	expect(input.id).toBe('edit-text');
	expect(input.value).toBe('Movable');
	expect(document.activeElement).toBe(input);
	// The drawn text gives way to the editor, and the handles step aside.
	expect(view.ui.group('1').hasAttribute('data-editing-text')).toBe(true);
	expect(view.ui.viewport.dataset.textEditing).toBe('');
	input.value = 'Edited in place';
	view.key({ key: 'Enter' });
	expect(view.editor.editing).toBe(true);
	view.key({ key: 'Escape' });
	await view.ui.done();
	expect(view.editor.editing).toBe(false);
	expect(input.isConnected).toBe(false);
	expect(view.ui.viewport.dataset.textEditing).toBeUndefined();
	expect(view.ui.edits).toEqual([
		[{ type: 'replace-plain-text', pageId: '1', shapeId: '1', text: 'Edited in place' }],
	]);
	expect(view.text()).toBe('Edited in place');
	expect(document.activeElement).toBe(view.ui.viewport);
	await view.ui.controller.undo();
	expect(view.ui.controller.exportVsdx().bytes).toEqual(view.ui.bytes);
	view.end();
});

it('applies enabled AutoCorrect rules when it commits shape text', async () => {
	const view = await setup();
	try {
		view.editor.autoCorrect = { commonTypos: true, symbols: true };
		view.ui.select(['1']);
		view.editor.start();
		view.editor.input.value = 'Movable adn (c)';
		expect(await view.editor.commitDraft(false)).toMatchObject({
			status: 'committed',
			text: 'Movable and ©',
		});
		expect(view.text()).toBe('Movable and ©');
	} finally {
		view.end();
	}
});

it('starts from a typed character, replacing the text, and saves on a click elsewhere', async () => {
	const view = await setup();
	view.ui.select(['1']);
	view.editor.start('N');
	expect(view.editor.input.value).toBe('N');
	view.editor.input.value = 'New';
	// A click inside the editor stays in it; one on the canvas saves.
	view.editor.input.dispatchEvent(new Event('pointerdown', { bubbles: true }));
	expect(view.editor.editing).toBe(true);
	view.ui.svg.dispatchEvent(new Event('pointerdown', { bubbles: true }));
	await view.ui.done();
	expect(view.editor.editing).toBe(false);
	expect(view.text()).toBe('New');
	view.end();
});

it('saves when the selection moves on and makes no edit for unchanged text', async () => {
	const view = await setup();
	view.ui.select(['1']);
	view.editor.start();
	view.key({ key: 'Escape' });
	await view.ui.done();
	expect(view.ui.edits).toEqual([]);
	view.editor.start();
	view.editor.input.value = 'Saved on reselect';
	view.ui.select(['2']);
	await view.ui.done();
	expect(view.editor.editing).toBe(false);
	expect(view.text('1')).toBe('Saved on reselect');
	view.end();
});

it('keeps the draft across another edit to the same drawing', async () => {
	const view = await setup();
	view.ui.select(['1']);
	view.editor.start();
	view.editor.input.value = 'Draft';
	await view.ui.controller.applyEdits([
		{ type: 'move-shape', pageId: '1', shapeId: '1', x: 4.5, y: 7 },
	]);
	expect(view.editor.editing).toBe(true);
	expect(view.editor.input.value).toBe('Draft');
	// A page redraw replaces the canvas content; the editor comes back with its draft and caret.
	view.editor.input.setSelectionRange(2, 2);
	view.ui.viewport.replaceChildren(view.ui.svg);
	view.editor.render(view.ui.controller.state);
	expect(view.editor.input.isConnected).toBe(true);
	expect(document.activeElement).toBe(view.editor.input);
	expect(view.editor.input.selectionStart).toBe(2);
	view.key({ key: 'Escape' });
	await view.ui.done();
	expect(view.text()).toBe('Draft');
	view.end();
});

it('needs one selected shape and an editable source', async () => {
	const view = await setup();
	expect(view.editor.start()).toBe(false);
	expect(view.messages).toEqual(['Select one shape to edit its text.']);
	view.ui.select(['1', '2']);
	expect(view.editor.start()).toBe(false);
	view.end();
	const preview = await setup(false);
	preview.ui.select(['1']);
	expect(preview.editor.start()).toBe(false);
	expect(preview.messages).toEqual(['This drawing cannot be edited.']);
	expect(preview.editor.input.isConnected).toBe(false);
	preview.end();
});

it('follows the Proofing option for the browser spell checker', async () => {
	const view = await setup();
	expect(view.editor.input.spellcheck).toBe(true);
	view.editor.spellcheck = false;
	view.ui.select(['1']);
	view.editor.start();
	expect(view.editor.input.spellcheck).toBe(false);
	view.editor.spellcheck = true;
	expect(view.editor.input.spellcheck).toBe(true);
	view.end();
});

it('keeps the shape frame and scrolls long text when auto-size is off', async () => {
	const view = await setup();
	view.editor.autoSize = false;
	view.ui.select(['1']);
	view.editor.start();
	const style = view.editor.input.style;
	expect(style.overflowY).toBe('auto');
	// The frame is the shape's own; text is never allowed to grow it.
	const fixed = style.height;
	view.editor.input.value = 'line\n'.repeat(40);
	view.editor.input.dispatchEvent(new Event('input'));
	expect(view.editor.input.style.height).toBe(fixed);
	view.end();
});

it('lets the frame follow its text again when auto-size is on', async () => {
	const view = await setup();
	view.editor.autoSize = false;
	view.ui.select(['1']);
	view.editor.start();
	view.editor.autoSize = true;
	view.editor.input.dispatchEvent(new Event('input'));
	expect(view.editor.input.style.overflowY).toBe('');
	view.end();
});

it('formats the selected characters while the editor stays open', async () => {
	const view = await setup();
	const formatting = new ViewerFormatting(
		document.createElement('div').attachShadow({ mode: 'open' }),
		view.ui.controller,
		(run) => void run(),
		() => view.editor,
	);
	view.editor.onFormat = (property) => formatting.run({ type: 'text-toggle', property });
	view.ui.select(['1']);
	view.editor.start();
	const { input } = view.editor;
	input.value = 'Moved now';
	input.setSelectionRange(0, 5);
	view.key({ key: 'b', ctrlKey: true });
	await vi.waitFor(() => expect(view.ui.edits).toHaveLength(1));
	await view.ui.done();
	expect(view.ui.edits.at(-1)).toEqual([
		{ type: 'replace-plain-text', pageId: '1', shapeId: '1', text: 'Moved now' },
		{
			type: 'format-text',
			pageId: '1',
			shapeId: '1',
			bold: true,
			range: { start: 0, end: 5, expectedText: 'Moved now' },
		},
	]);
	expect(view.editor.editing).toBe(true);
	expect([input.selectionStart, input.selectionEnd]).toEqual([0, 5]);
	// Without a selection the key leaves the shape alone.
	input.setSelectionRange(2, 2);
	view.key({ key: 'i', ctrlKey: true });
	expect(view.ui.edits).toHaveLength(1);
	// What was typed is corrected with it, and the selection stays on the same word.
	view.editor.autoCorrect = { commonTypos: true, symbols: true };
	input.value = 'Moved now (c) here';
	input.setSelectionRange(14, 18);
	view.key({ key: 'b', ctrlKey: true });
	await vi.waitFor(() => expect(view.ui.edits).toHaveLength(2));
	await view.ui.done();
	expect(input.value).toBe('Moved now © here');
	expect([input.selectionStart, input.selectionEnd]).toEqual([12, 16]);
	expect(view.text()).toBe('Moved now © here');
	await view.ui.controller.undo();
	expect(view.text()).toBe('Moved now');
	view.end();
});
