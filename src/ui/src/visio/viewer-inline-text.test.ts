import { afterEach, describe, expect, it, vi } from 'vitest';
import { cell, fixture, rectangle, section, shape } from '../../../core/visio/test-fixtures';
import { pointerViewer } from './__fixtures__/pointer-viewer';
import { ViewerFormatting } from './viewer-formatting';
import { TYPED_FORMAT_MESSAGE, TYPED_FORMAT_REFUSED, ViewerInlineText } from './viewer-inline-text';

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

it('writes vertical text from the top, its lines from the right of the box', async () => {
	const view = await setup();
	const { input } = view.editor;
	view.ui.select(['1']);
	const { text } = view.ui.controller.state.document!.pages[0]!.shapes[0]!;
	Object.assign(text, { vertical: true, verticalAlign: 'top' });
	const sides = vi.spyOn(input, 'scrollWidth', 'get').mockReturnValue(30);
	view.editor.start();
	const { width } = view.ui.group('1').getBoundingClientRect();
	const shown = Math.max(48, width);
	expect(input.style.writingMode).toBe('vertical-rl');
	expect([input.style.width, input.style.paddingRight]).toEqual([`${shown}px`, '0px']);
	const left = Number.parseFloat(input.style.left);
	// More lines than there is room for: the box grows to the left, away from the first of them.
	sides.mockReturnValue(shown + 40);
	view.editor.render(view.ui.controller.state);
	expect(input.style.width).toBe(`${shown + 40}px`);
	expect(Number.parseFloat(input.style.left)).toBe(left - 40);
	view.key({ key: 'Escape' });
	// The next text is horizontal again.
	delete text.vertical;
	view.editor.start();
	expect(input.style.writingMode).toBe('');
	expect(input.style.paddingRight).toBe('');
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
	// Without a selection the key waits for the text typed next, and moving on forgets it.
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

describe('a character format at the insertion point', () => {
	async function formatted(controls = '') {
		const view = await setup();
		const root = document.createElement('div').attachShadow({ mode: 'open' });
		root.innerHTML = controls;
		const formatting = new ViewerFormatting(
			root,
			view.ui.controller,
			(run) => void run().catch(() => {}),
			() => view.editor,
		);
		view.editor.onFormat = (property) => formatting.run({ type: 'text-toggle', property });
		view.editor.onCaret = () => formatting.render(view.ui.controller.state);
		view.ui.select(['1']);
		const { input } = view.editor;
		const replace = (start: number, end: number, text: string) => {
			input.value = input.value.slice(0, start) + text + input.value.slice(end);
			input.setSelectionRange(start + text.length, start + text.length);
			input.dispatchEvent(new Event('input'));
		};
		return {
			...view,
			root,
			replace,
			formatting,
			input,
			ctrl: (key: string) => view.key({ key, ctrlKey: true }),
			type(text: string) {
				for (const character of text) {
					replace(input.selectionStart, input.selectionEnd, character);
				}
			},
			caret(at: number, end = at) {
				input.setSelectionRange(at, end);
				input.dispatchEvent(new KeyboardEvent('keyup'));
			},
			runs: () =>
				view.ui.controller.state.document!.pages[0]!.shapes[0]!.text.runs.map(
					(run) =>
						run.text +
						(run.bold ? ' b' : '') +
						(run.italic ? ' i' : '') +
						(run.underline ? ' u' : ''),
				),
		};
	}

	it('goes to the text typed next, in one undo step with it', async () => {
		const view = await formatted();
		view.editor.start();
		view.type(' as ');
		view.ctrl('b');
		expect(view.ui.edits).toEqual([]);
		expect(view.messages.at(-1)).toBe(TYPED_FORMAT_MESSAGE);
		view.type('bol');
		view.ctrl('i');
		view.type('d');
		view.ctrl('b');
		view.ctrl('i');
		view.type(' now');
		expect(await view.editor.commitDraft()).toMatchObject({ status: 'committed' });
		expect(view.runs()).toEqual(['Movable as ', 'bol b', 'd b i', ' now']);
		await view.ui.controller.undo();
		expect(view.ui.controller.exportVsdx().bytes).toEqual(view.ui.bytes);
		view.end();
	});

	it('shows on the ribbon and is forgotten when the insertion point moves', async () => {
		const view = await formatted('<button command="bold"></button><p data-combo="font-size"></p>');
		const pressed = () => view.root.querySelector('[command="bold"]')!.getAttribute('pressed');
		view.editor.start();
		expect(pressed()).toBe('false');
		view.ctrl('b');
		expect(pressed()).toBe('true');
		view.formatting.run({ type: 'font-size', value: 24 });
		expect(view.editor.caretFormat).toEqual({ bold: true, fontSize: 24 });
		expect(view.root.querySelector<HTMLSelectElement>('[data-combo]')!.value).toBe('24');
		view.caret(2);
		expect(pressed()).toBe('false');
		view.caret(7);
		view.type('!');
		await view.editor.commitDraft();
		expect(view.runs()).toEqual(['Movable!']);
		view.end();
	});

	it('keeps to its characters while the text around them changes', async () => {
		const view = await formatted();
		view.editor.autoCorrect = { commonTypos: true, symbols: true };
		view.editor.start();
		view.ctrl('u');
		view.type('ee');
		view.caret(0);
		view.type('adn ');
		view.caret(13);
		view.type(' (c)');
		view.replace(5, 6, '');
		await view.editor.commitDraft();
		// What follows the underlined characters takes their format, as the character before does.
		expect(view.runs()).toEqual(['and Mvable', 'ee © u']);
		view.end();
	});

	it('formats text typed into a shape without any', async () => {
		const view = await formatted();
		view.editor.start();
		view.input.value = '';
		await view.editor.commitDraft();
		expect(view.text()).toBe('');
		view.editor.start();
		view.ctrl('b');
		view.type('New');
		await view.editor.commitDraft();
		expect(view.runs()).toEqual(['New b']);
		view.end();
	});

	it('goes with a command for selected text, and counts when the text itself is the same', async () => {
		const view = await formatted();
		view.editor.start();
		view.replace(6, 7, '');
		view.ctrl('b');
		view.type('e');
		expect(view.input.value).toBe('Movable');
		view.caret(0, 3);
		view.ctrl('i');
		await vi.waitFor(() => expect(view.runs()).toEqual(['Mov i', 'abl', 'e b']));
		await view.ui.done();
		expect(view.ui.edits).toHaveLength(1);
		expect(view.editor.selection?.saved).toBe(true);
		// The stored bold character is read back: the command takes it off again.
		view.caret(6, 7);
		view.ctrl('b');
		await vi.waitFor(() => expect(view.runs()).toEqual(['Mov i', 'abl', 'e']));
		view.end();
	});

	it('survives another edit to the drawing', async () => {
		const view = await formatted();
		view.editor.start();
		view.ctrl('b');
		view.type('X');
		await view.ui.controller.applyEdits([
			{ type: 'move-shape', pageId: '1', shapeId: '1', x: 4.5, y: 7 },
		]);
		view.type('Y');
		await view.editor.commitDraft();
		expect(view.runs()).toEqual(['Movable', 'XY b']);
		view.end();
	});

	it('keeps the text when the shape refuses the format', async () => {
		const view = await formatted();
		const apply = view.ui.controller.applyEdits.bind(view.ui.controller);
		vi.spyOn(view.ui.controller, 'applyEdits').mockImplementation((edits) =>
			edits.some((edit) => edit.type === 'format-text')
				? Promise.reject(new Error('This text is formatted by a numbered row of its style.'))
				: apply(edits),
		);
		view.editor.start();
		view.ctrl('b');
		view.type('!');
		expect(await view.editor.commitDraft()).toMatchObject({ status: 'committed' });
		expect(view.runs()).toEqual(['Movable!']);
		expect(view.messages.at(-1)).toBe(TYPED_FORMAT_REFUSED);
		view.end();
	});

	it('applies Text dialog character properties at an insertion point to text typed next', async () => {
		const view = await formatted();
		const { TextDialogTargets } = await import('./text-dialog-targets');
		view.editor.start();
		view.caret(7, 7);
		const page = view.ui.controller.state.document!.pages[0]!;
		const shape = page.shapes[0]!;
		const targets = new TextDialogTargets(view.ui.controller, () => view.editor);
		targets.take(page, [shape]);
		const { caret, rest } = targets.splitCaretPatch({ bold: true, spaceBefore: 6 });
		expect(caret).toEqual({ bold: true });
		expect(rest).toEqual({ spaceBefore: 6 });
		view.editor.formatCaret(caret!);
		view.type('!');
		await view.editor.commitDraft();
		expect(view.runs()).toEqual(['Movable', '! b']);
		view.end();
	});
});

describe('a stencil shape whose text has several formats', () => {
	const size = cell('Width', 2) + cell('Height', 1);
	const rows = section(
		'Character',
		`<Row IX="0">${cell('Style', 0)}</Row><Row IX="1">${cell('Style', 1)}</Row>`,
	);
	async function stencil() {
		const view = await setup();
		await view.ui.controller.load(
			await fixture({
				masters: [
					{
						id: '4',
						shapes: shape(
							'9',
							`${size}${rectangle}${rows}<Text>Step <cp IX="1"/>one<cp IX="0"/> of two\n</Text>`,
						),
					},
				],
				pages: [
					{
						id: '1',
						contents: `<Shapes>${shape('1', cell('PinX', 3) + cell('PinY', 5), 'Master="4"')}</Shapes>`,
					},
				],
			}),
		);
		return {
			...view,
			async retype(text: string) {
				view.ui.select(['1']);
				view.editor.start();
				view.editor.input.value = text;
				const { status } = await view.editor.commitDraft();
				await view.ui.done();
				expect([status, view.messages]).toEqual(['committed', []]);
				return view.ui.controller.state
					.document!.pages[0]!.shapes[0]!.text.runs.filter((run) => run.text)
					.map((run) => run.text + (run.bold ? ' b' : ''));
			},
		};
	}

	it('keeps the formats around what is typed, the first time and again', async () => {
		const view = await stencil();
		expect(await view.retype('Step one of three')).toEqual(['Step ', 'one b', ' of three']);
		expect(await view.retype('Stage one of three')).toEqual(['Stage ', 'one b', ' of three']);
		await view.ui.controller.undo();
		await view.ui.controller.undo();
		expect(view.text()).toBe('Step one of two');
		view.end();
	});

	it('takes line breaks, and a new text in the format of the first characters', async () => {
		const view = await stencil();
		expect((await view.retype('Step\none of two')).slice(-2)).toEqual(['one b', ' of two']);
		expect(await view.retype('New')).toEqual(['New']);
		expect(await view.retype('Newer')).toEqual(['Newer']);
		expect(await view.retype('')).toEqual([]);
		expect(await view.retype('Last')).toEqual(['Last']);
		view.end();
	});
});

it('scales an exact line height with the size its text is shown at, which has a minimum', async () => {
	const view = await setup();
	await view.ui.controller.load(
		await fixture({
			pages: [
				{
					id: '1',
					contents: `<Shapes>${shape(
						'1',
						`${cell('Width', 2)}${cell('Height', 1)}${rectangle}${section(
							'Character',
							`<Row IX="0">${cell('Size', 12 / 72)}</Row>`,
						)}${section(
							'Paragraph',
							`<Row IX="0">${cell('SpLine', 15 / 72)}${cell('Flags', 1)}${cell('HorzAlign', 0)}</Row>`,
						)}<Text>one\ntwo</Text>`,
					)}</Shapes>`,
				},
			],
		}),
	);
	view.ui.select(['1']);
	const { style } = view.editor.input;
	const ratio = () => Number.parseFloat(style.lineHeight) / Number.parseFloat(style.fontSize);
	view.ui.controller.setZoom(0.25);
	view.editor.start();
	expect(style.fontSize).toBe('8px');
	expect(ratio()).toBeCloseTo(1.25);
	view.key({ key: 'Escape' });
	view.ui.controller.setZoom(2);
	view.editor.start();
	expect(style.fontSize).toBe('32px');
	expect(ratio()).toBeCloseTo(1.25);
	expect([style.direction, style.textAlign]).toEqual(['rtl', 'right']);
	view.end();
});

it('gives the lines of mixed fonts the height they are painted with', async () => {
	const view = await setup();
	const rows = ['Arial', 'Courier New'].map(
		(font, index) => `<Row IX="${index}">${cell('Font', font)}${cell('Size', 12 / 72)}</Row>`,
	);
	await view.ui.controller.load(
		await fixture({
			pages: [
				{
					id: '1',
					contents: `<Shapes>${shape(
						'1',
						`${cell('Width', 2)}${cell('Height', 1)}${rectangle}${section(
							'Character',
							rows.join(''),
						)}<Text><cp IX="0"/>one <cp IX="1"/>two</Text>`,
					)}</Shapes>`,
				},
			],
		}),
	);
	view.ui.select(['1']);
	view.editor.start();
	expect(Number(view.editor.input.style.lineHeight)).toBeCloseTo(1.2 * (0.776 + 1 - 0.765), 6);
	view.end();
});
