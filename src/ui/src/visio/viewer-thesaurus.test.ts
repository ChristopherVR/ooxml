// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import type { ProofingProviders } from 'ooxml-core/embedding';
import { editVsdx, parseVsdx, type VisioEdit } from 'ooxml-core/visio';
import { demoDocument } from 'ooxml-core/visio/ui';
import { cell, fixture, rectangle, shape } from '../../../core/visio/test-fixtures';
import type { OfficeUiProofingDialog } from '../proofing/proofing-dialog';
import { mountViewer } from './binding';
import { ViewerController } from './controller';
import { registerViewerControls } from './office-ui';
import { buildRibbonPanels } from './ribbon';
import { ViewerInlineText } from './viewer-inline-text';
import { ViewerTextFeatures } from './viewer-text-features';

afterEach(() => {
	document.body.replaceChildren();
	vi.restoreAllMocks();
});

const box = `${cell('PinX', 2)}${cell('PinY', 2)}${cell('Width', 4)}${cell('Height', 2)}${rectangle}`;

async function setup(content = '<Text>START fast car</Text>', services?: ProofingProviders) {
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
			pages: [{ id: '0', contents: `<Shapes>${shape('1', `${box}${content}`)}</Shapes>` }],
		}),
	);
	const lookup = vi.fn(async (_word: string, _options?: { language?: string }) => ['quick']);
	const providers = services ?? { thesaurus: { lookup }, language: 'en-GB' };
	const host = document.createElement('div');
	document.body.append(host);
	const root = host.attachShadow({ mode: 'open' });
	const viewport = document.createElement('div');
	root.append(viewport);
	const button = document.createElement('button');
	button.setAttribute('command', 'thesaurus');
	root.append(button);
	const editor = new ViewerInlineText(viewport, controller, () => {});
	const messages: string[] = [];
	const features = new ViewerTextFeatures(
		root,
		viewport,
		controller,
		(message) => messages.push(message),
		(run, success) =>
			void run().then(
				() => messages.push(success),
				(error) => messages.push(String(error)),
			),
		() => {},
		() => editor,
		{ providers: () => providers, locale: () => 'de' },
	);
	const release = [editor.wire(), features.wire()];
	release.push(
		controller.subscribe((state) => {
			editor.render(state);
			features.render(state, true);
		}),
	);
	features.render(controller.state, true);
	const element = () => root.querySelector<OfficeUiProofingDialog>('office-ui-proofing-dialog');
	const settle = async () => {
		for (let turn = 0; turn < 5; turn++) await Promise.resolve();
		await element()?.updateComplete;
	};
	return {
		controller,
		edits,
		messages,
		lookup,
		button,
		editor,
		features,
		select: () => controller.selectShape({ id: '1', name: 'Shape 1', pageId: '0' }),
		async open() {
			features.run('thesaurus');
			await vi.waitFor(() => expect(element()).toBeTruthy());
			await settle();
		},
		/** Take the only synonym. */
		async choose() {
			[...element()!.shadowRoot!.querySelectorAll('button')]
				.find((item) => /quick$/.test(item.getAttribute('aria-label') ?? ''))!
				.click();
			await settle();
		},
		closed: () => !element(),
		status: () => element()!.shadowRoot!.querySelector('[role="status"]')!.textContent!.trim(),
		text: () => controller.state.document!.pages[0]!.shapes[0]!.text,
		dispose: () => release.forEach((run) => run()),
	};
}

it('is disabled with the reason without a service, a shape or text', async () => {
	const none = await setup(undefined, {});
	none.select();
	expect(none.button.disabled).toBe(true);
	expect(none.button.title).toMatch(/No thesaurus dictionary/);
	none.dispose();
	const view = await setup('<Text/>');
	expect(view.button.title).toMatch(/Select one shape/);
	view.select();
	expect(view.button.title).toMatch(/has no text/);
	view.features.run('thesaurus');
	expect(view.messages).toEqual(['The shape has no text.']);
	expect(view.lookup).not.toHaveBeenCalled();
	view.dispose();
});

it('looks up the first word of the shape and replaces it in one undo step', async () => {
	const view = await setup();
	view.select();
	expect(view.button.disabled).toBe(false);
	await view.open();
	expect(view.lookup).toHaveBeenCalledExactlyOnceWith(
		'START',
		expect.objectContaining({ language: 'en-GB' }),
	);
	await view.choose();
	expect(view.closed()).toBe(true);
	await vi.waitFor(() => expect(view.messages).toEqual(['Replaced the word.']));
	expect(view.text().plainText).toBe('quick fast car');
	expect(view.edits).toHaveLength(1);
	await view.controller.undo();
	expect(view.text().plainText).toBe('START fast car');
	view.dispose();
});

it('replaces the word at the insertion point, or the selected text, in the open editor', async () => {
	const view = await setup();
	view.select();
	view.editor.start();
	view.editor.input.setSelectionRange(8, 8);
	await view.open();
	expect(view.lookup).toHaveBeenLastCalledWith('fast', expect.anything());
	await view.choose();
	expect(view.editor.input.value).toBe('START quick car');
	expect(view.edits).toEqual([]);
	view.editor.input.setSelectionRange(5, 12);
	await view.open();
	expect(view.lookup).toHaveBeenLastCalledWith('quick', expect.anything());
	view.editor.input.value = 'Something else';
	await view.choose();
	expect(view.closed()).toBe(false);
	expect(view.status()).not.toBe('');
	expect(view.editor.input.value).toBe('Something else');
	view.dispose();
});

it('replaces nothing once the drawing changed', async () => {
	const view = await setup();
	view.select();
	await view.open();
	await view.controller.applyEdits([
		{ type: 'replace-plain-text', pageId: '0', shapeId: '1', text: 'START again' },
	]);
	await view.choose();
	expect(view.closed()).toBe(false);
	expect(view.text().plainText).toBe('START again');
	expect(view.edits).toHaveLength(1);
	view.dispose();
});

it('follows the customization of the viewer', () => {
	const host = document.createElement('div');
	document.body.append(host);
	const viewer = mountViewer(host, { document: structuredClone(demoDocument) });
	const root = viewer.element.shadowRoot!;
	// The Review tab is built when it is first shown.
	buildRibbonPanels(root.querySelector<HTMLElement>('.toolbar')!);
	const button = root.querySelector<HTMLElement>('[command="thesaurus"]')!;
	expect(button.title).toMatch(/No thesaurus dictionary/);
	viewer.update({ customization: { proofing: { thesaurus: { lookup: async () => [] } } } });
	expect(button.title).not.toMatch(/No thesaurus dictionary/);
	viewer.update({ customization: null });
	expect(button.title).toMatch(/No thesaurus dictionary/);
	viewer.destroy();
});

it('translates shape text with a host translation provider in one undo step', async () => {
	const translate = vi.fn(async () => 'SCHNELL schnelles Auto');
	const view = await setup('<Text>START fast car</Text>', {
		translation: {
			languages: [{ code: 'de', name: 'German' }],
			translate,
		},
		language: 'en-GB',
	});
	const translateBtn = document.createElement('button');
	translateBtn.setAttribute('command', 'translate');
	view.button.parentNode!.append(translateBtn);
	view.select();
	view.features.render(view.controller.state, true);
	expect(translateBtn.disabled).toBe(false);

	const root = view.button.getRootNode() as ShadowRoot;
	view.features.run('translate');
	await vi.waitFor(() => expect(root.querySelector('office-ui-proofing-dialog')).toBeTruthy());
	const dialog = root.querySelector<OfficeUiProofingDialog>('office-ui-proofing-dialog')!;
	for (let turn = 0; turn < 5; turn++) await Promise.resolve();
	await dialog.updateComplete;
	const runBtn = [...dialog.shadowRoot!.querySelectorAll('button')].find((b) =>
		/Übersetzen|Translate/i.test(b.textContent ?? ''),
	);
	expect(runBtn).toBeTruthy();
	runBtn!.click();
	await vi.waitFor(() => expect(translate).toHaveBeenCalled());
	const insertBtn = () =>
		[...dialog.shadowRoot!.querySelectorAll('button')].find((b) =>
			/^(?:Ersetzen|Replace)$/i.test((b.textContent ?? '').trim()),
		);
	await vi.waitFor(() => {
		expect(insertBtn()).toBeTruthy();
		expect(insertBtn()!.disabled).toBe(false);
	});
	insertBtn()!.click();
	await vi.waitFor(() => expect(view.text().plainText).toBe('SCHNELL schnelles Auto'));
	await view.controller.undo();
	expect(view.text().plainText).toBe('START fast car');
	view.dispose();
});

it('checks and replaces misspelled words across page shapes with a host spelling provider', async () => {
	const check = vi.fn(async (words: readonly string[]) =>
		words.includes('teh') ? { teh: ['the'] } : {},
	);
	const view = await setup('<Text>START teh car</Text>', {
		spelling: { check },
		language: 'en-GB',
	});
	view.select();
	const root = view.button.getRootNode() as ShadowRoot;
	view.features.run('spelling');
	await vi.waitFor(() => expect(root.querySelector('office-ui-proofing-dialog')).toBeTruthy());
	const dialog = root.querySelector<OfficeUiProofingDialog>('office-ui-proofing-dialog')!;
	await vi.waitFor(() => expect(check).toHaveBeenCalled());
	for (let turn = 0; turn < 5; turn++) await Promise.resolve();
	await dialog.updateComplete;
	const changeBtn = [...dialog.shadowRoot!.querySelectorAll('button')].find((b) =>
		/Ändern|Change/i.test(b.textContent ?? ''),
	);
	expect(changeBtn).toBeTruthy();
	changeBtn!.click();
	await vi.waitFor(() => expect(view.text().plainText).toBe('START the car'));
	await view.controller.undo();
	expect(view.text().plainText).toBe('START teh car');
	view.dispose();
});
