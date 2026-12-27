// @vitest-environment jsdom
import { editVsdx, parseVsdx, type VisioEdit } from 'ooxml-core/visio';
import { afterEach, expect, it, vi } from 'vitest';
import { cell, fixture, rectangle, shape } from '../../../core/visio/test-fixtures';
import { ViewerController } from './controller';
import { registerViewerControls } from './office-ui';
import { ViewerInlineText } from './viewer-inline-text';
import { ViewerTextFeatures } from './viewer-text-features';

afterEach(() => {
	document.body.replaceChildren();
	vi.restoreAllMocks();
});

const box = `${cell('PinX', 2)}${cell('PinY', 2)}${cell('Width', 4)}${cell('Height', 2)}${rectangle}`;

async function setup() {
	registerViewerControls();
	const edits: VisioEdit[][] = [];
	const controller = new ViewerController(
		parseVsdx,
		() => {},
		async (bytes, commands) => {
			edits.push([...commands]);
			const result = await editVsdx(bytes, commands);
			return { ...result, document: await parseVsdx(result.bytes) };
		},
	);
	await controller.load(
		await fixture({
			document: '<FaceNames><FaceName ID="0" Name="Arial"/></FaceNames>',
			pages: [
				{
					id: '0',
					contents: `<Shapes>${shape('1', `${box}<Text>one\ntwo\nthree</Text>`)}</Shapes>`,
				},
			],
		}),
	);
	const host = document.createElement('div');
	document.body.append(host);
	const root = host.attachShadow({ mode: 'open' });
	const viewport = document.createElement('div');
	root.append(viewport);
	const editor = new ViewerInlineText(viewport, controller, () => {});
	const features = new ViewerTextFeatures(
		root,
		viewport,
		controller,
		() => {},
		() => {},
		() => {},
		() => editor,
	);
	const release = [editor.wire(), features.wire()];
	release.push(
		controller.subscribe((state) => {
			editor.render(state);
			features.render(state, true);
		}),
	);
	controller.selectShape({ id: '1', name: 'Shape 1', pageId: '0' });
	expect(editor.start()).toBe(true);
	const dialog = () => root.querySelector<HTMLElement & { open: boolean }>('.text-dialog');
	return {
		edits,
		controller,
		editor,
		features,
		dialog,
		open: async (feature: 'text-dialog' | 'paragraph-dialog') => {
			features.run(feature);
			await vi.waitFor(() => expect(dialog()?.open).toBe(true));
		},
		input: (name: string) => root.querySelector<HTMLInputElement>(`[name="text-${name}"]`)!,
		hint: () => dialog()!.querySelector(':scope > .text-dialog-note')!.textContent,
		press: (button: string) =>
			root
				.querySelector(`[command="text-dialog-${button}"]`)!
				.dispatchEvent(new CustomEvent('office-command')),
		text: () => controller.state.document!.pages[0]!.shapes[0]!.text,
		dispose: () => release.forEach((run) => run()),
	};
}

it('formats the selected text with what was typed, in one undo step, and keeps the editor open', async () => {
	const view = await setup();
	view.editor.input.value = 'one\ntwo!\nthree';
	view.editor.input.setSelectionRange(4, 7);
	await view.open('paragraph-dialog');
	expect(view.hint()).toMatch(/selected text/);
	view.input('lineSpacing').value = '2';
	view.input('tabStops').value = '72 center';
	view.input('fontStyle').value = 'bold';
	view.press('ok');
	await vi.waitFor(() => expect(view.dialog()!.open).toBe(false));
	expect(view.edits).toHaveLength(1);
	expect(view.text().runs.map((run) => [run.text, run.bold])).toEqual([
		['one\n', false],
		['two', true],
		['!\n', false],
		['three', false],
	]);
	expect(view.text().paragraphs!.map((item) => item.lineSpacing.value)).toEqual([1.2, 2, 1.2]);
	expect(view.text().paragraphs!.map((item) => !!item.tabs?.some((stop) => stop.position))).toEqual(
		[false, true, false],
	);
	expect(view.editor.editing).toBe(true);
	await view.controller.undo();
	expect(view.text().plainText).toBe('one\ntwo\nthree');
	view.dispose();
});

it('formats the paragraph at the insertion point, and the text typed next', async () => {
	const view = await setup();
	view.editor.input.setSelectionRange(5, 5);
	await view.open('text-dialog');
	expect(view.hint()).toMatch(/text typed next/);
	view.input('spaceAfter').value = '6';
	view.input('fontStyle').value = 'italic';
	view.press('apply');
	await vi.waitFor(() => expect(view.editor.caretFormat).toEqual({ italic: true }));
	expect(view.text().paragraphs!.map((item) => item.spaceAfter > 0)).toEqual([false, true, false]);
	// The text that is there keeps its characters; the dialog goes on showing what was chosen.
	expect(view.text().runs.some((run) => run.italic)).toBe(false);
	expect(view.input('spaceAfter').value).toBe('6');
	expect(view.input('fontStyle').value).toBe('italic');
	const { input } = view.editor;
	expect(input.selectionStart).toBe(5);
	input.value = 'one\nt!wo\nthree';
	input.setSelectionRange(6, 6);
	input.dispatchEvent(new Event('input'));
	await view.editor.commit(false);
	expect(
		view
			.text()
			.runs.filter((run) => run.italic)
			.map((run) => run.text),
	).toEqual(['!']);
	view.dispose();
});

it('formats whole shapes when no text is being edited', async () => {
	const view = await setup();
	await view.editor.commit(false);
	await view.open('text-dialog');
	expect(view.hint()).toMatch(/whole text of every selected shape/);
	view.input('spaceAfter').value = '6';
	view.press('ok');
	await vi.waitFor(() => expect(view.dialog()!.open).toBe(false));
	expect(view.text().paragraphs!.every((item) => item.spaceAfter > 0)).toBe(true);
	view.dispose();
});
