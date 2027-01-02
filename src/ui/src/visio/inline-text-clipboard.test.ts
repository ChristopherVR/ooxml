import { afterEach, expect, it, vi } from 'vitest';
import { pointerViewer } from './__fixtures__/pointer-viewer';
import { PASTED_PLAIN } from './inline-text-clipboard';
import { PASTE_SPECIAL_STRINGS } from './locales/paste-special';
import { ViewerInlineText } from './viewer-inline-text';

afterEach(() => {
	document.body.replaceChildren();
	Reflect.deleteProperty(navigator, 'clipboard');
});
async function setup() {
	const ui = await pointerViewer(false, true);
	const messages: string[] = [];
	const editor = new ViewerInlineText(ui.viewport, ui.controller, (message) =>
		messages.push(message),
	);
	const dispose = editor.wire();
	const unsubscribe = ui.controller.subscribe((state) => editor.render(state));
	ui.select(['1']);
	editor.start();
	const { input } = editor;
	const box = () => ui.viewport.querySelector<HTMLElement>('#edit-text-formatted');
	/** A clipboard event with these contents; what a copy put in them. */
	const send = (type: 'copy' | 'cut' | 'paste', contents: Record<string, string> = {}) => {
		const event = new Event(type, { bubbles: true, cancelable: true });
		const clipboardData = {
			getData: (format: string) => contents[format] ?? '',
			setData: (format: string, value: string) => void (contents[format] = value),
		};
		Object.defineProperty(event, 'clipboardData', { value: clipboardData });
		(box() ?? input).dispatchEvent(event);
		return { event, contents };
	};
	const key = (init: KeyboardEventInit) =>
		(box() ?? input).dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, ...init }));
	const save = async () => {
		await editor.commit(false);
		return ui.controller.state.document!.pages[0]!.shapes.find(({ id }) => id === '1')!.text;
	};
	return {
		ui,
		editor,
		input,
		messages,
		box,
		send,
		key,
		save,
		end() {
			unsubscribe();
			dispose();
			ui.dispose();
		},
	};
}
const RICH = { 'text/html': '<b>bold</b> <i>lean</i>', 'text/plain': 'bold lean' };

it('pastes formatted text, shows it, and stores the text with its formats as one change', async () => {
	const view = await setup();
	expect(view.send('paste', RICH).event.defaultPrevented).toBe(true);
	await vi.waitFor(() => expect(view.input.value).toBe('Movablebold lean'));
	expect(view.box()!.textContent).toBe('Movablebold lean');
	// One step back takes the paste out again, and forward brings its formats too.
	view.key({ key: 'z', ctrlKey: true });
	expect(view.input.value).toBe('Movable');
	view.key({ key: 'y', ctrlKey: true });
	const text = await view.save();
	expect(text.runs.map((run) => [run.text, run.bold, run.italic])).toEqual([
		['Movable', false, false],
		['bold', true, false],
		[' ', false, false],
		['lean', false, true],
	]);
	expect(view.ui.edits).toHaveLength(1);
	view.end();
});

it('pastes the text alone with Ctrl+Shift+V, and in a plain field leaves that to the browser', async () => {
	const view = await setup();
	view.key({ key: 'V', ctrlKey: true, shiftKey: true });
	expect(view.send('paste', RICH).event.defaultPrevented).toBe(false);
	// The next paste has its formats again.
	view.send('paste', RICH);
	await vi.waitFor(() => expect(view.box()).not.toBeNull());
	view.key({ key: 'V', ctrlKey: true, shiftKey: true });
	view.send('paste', { ...RICH, 'text/plain': 'two\r\nlines' });
	expect(view.input.value).toBe('Movablebold leantwo\nlines');
	view.end();
});

it('keeps text that looks like the text around it in the plain field', async () => {
	const view = await setup();
	view.send('paste', { 'text/html': '<p>same</p>', 'text/plain': 'same' });
	await vi.waitFor(() => expect(view.input.value).toBe('Movablesame'));
	expect(view.box()).toBeNull();
	view.end();
});

it('does not put a paste that was still loading into the text of another edit', async () => {
	const view = await setup();
	view.send('paste', RICH);
	await view.editor.commit(false);
	view.editor.start();
	await new Promise((resolve) => setTimeout(resolve, 50));
	expect(view.input.value).toBe('Movable');
	view.end();
});

it('pastes text with too many formats alone, and says so', async () => {
	const view = await setup();
	const html = Array.from({ length: 120 }, (_, at) => `<b>a</b>${at}<i>b</i>`).join('');
	view.send('paste', { 'text/html': html, 'text/plain': 'many' });
	await vi.waitFor(() => expect(view.messages).toEqual([PASTED_PLAIN]));
	expect(view.input.value).toMatch(/^Movablea0ba1b/);
	expect((await view.save()).runs).toHaveLength(1);
	view.end();
});

it('copies and cuts the selected text with its formats, unless the host does not allow it', async () => {
	const view = await setup();
	view.send('paste', RICH);
	await vi.waitFor(() => expect(view.box()).not.toBeNull());
	view.input.setSelectionRange(7, 11);
	const { contents } = view.send('copy');
	expect(contents['text/plain']).toBe('bold');
	expect(contents['text/html']).toContain('font-weight:bold');
	view.editor.clipboard.blocked = () => true;
	const refused = view.send('cut');
	expect([refused.event.defaultPrevented, refused.contents]).toEqual([true, {}]);
	expect(view.input.value).toBe('Movablebold lean');
	view.editor.clipboard.blocked = () => false;
	view.send('cut');
	expect(view.input.value).toBe('Movable lean');
	view.end();
});

it('pastes what the browser lets it read, and leaves shapes to the drawing', async () => {
	const view = await setup();
	const readText = vi.fn(async () => 'words');
	Object.defineProperty(navigator, 'clipboard', { configurable: true, value: { readText } });
	expect(await view.editor.clipboard.read()).toBe(true);
	expect(view.input.value).toBe('Movablewords');
	readText.mockResolvedValue('OOXML-VISIO-SHAPES/1\n{}');
	expect(await view.editor.clipboard.read()).toBe(false);
	expect(view.input.value).toBe('Movablewords');
	view.end();
});

it('has every text of the Paste Special dialog in every language', () => {
	const [first, ...others] = Object.values(PASTE_SPECIAL_STRINGS).map((texts) =>
		Object.keys(texts),
	);
	for (const keys of others) expect(keys).toEqual(first);
});
