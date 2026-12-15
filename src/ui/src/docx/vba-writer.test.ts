// @vitest-environment jsdom
import { MessageChannel } from 'node:worker_threads';
import { afterEach, expect, it, vi } from 'vitest';
import { loadDocument } from 'ooxml-core/docx/load';
import { loadDocx } from 'ooxml-core/docx';
import {
	inspectBasicVbaProject,
	VbaRunner,
	VbaHostObjects,
	type VbaWorkerChannel,
} from 'ooxml-core/vba/run';
import { startVbaWorker, type VbaWorkerEndpoint } from 'ooxml-core/vba/worker';
import { buildBasicDocument } from '../../../core/vba/test-support/basic-package';
import * as sandbox from '../vba/host/index';
import { VBA_TRUST_EVENTS, VBA_MACROS_EVENTS, type OfficeUiVbaMacrosDialog } from '../vba/index';
import { registerDocxEditor } from './index';
import type { EditorCore } from './editor-core';
import { documentVbaHost } from './vba-host';
import { modelToDoc } from './model-adapter';

registerDocxEditor();
afterEach(() => {
	document.body.replaceChildren();
	vi.restoreAllMocks();
});

function worker(): VbaWorkerChannel {
	const { port1, port2 } = new MessageChannel();
	startVbaWorker(port2 as unknown as VbaWorkerEndpoint);
	return {
		postMessage: (message) => port1.postMessage(message),
		onMessage(listener) {
			port1.on('message', listener);
			return () => {
				port1.off('message', listener);
			};
		},
		terminate() {
			port1.close();
			port2.close();
		},
	};
}
function mount() {
	const editor = document.createElement('docx-editor');
	document.body.append(editor);
	const core = (editor as unknown as { core: EditorCore }).core;
	const registered = vi.spyOn(core.vba, 'document');
	return { editor, core, registered };
}

it('offers only the imported ODT source, even with a misleading file name, and clears it on replacement', async () => {
	const { editor, registered } = mount();
	const original = await buildBasicDocument();
	await editor.load(original, 'Renamed.docx');
	expect(registered).toHaveBeenLastCalledWith({ basic: 'text', bytes: expect.any(Function) });
	expect(editor.requiresConversionCopy).toBe(true);
	expect(editor.requiresMacroCopy).toBe(true);
	expect(editor.dirty).toBe(false);
	expect(editor.shadowRoot!.querySelector('office-ui-vba-trust-bar')).toBeNull();
	const saved = await editor.saveBytes();
	await editor.load(saved, 'Fake.odt');
	expect(registered).toHaveBeenLastCalledWith(undefined);
	expect(editor.requiresMacroCopy).toBe(false);
	expect(editor.requiresConversionCopy).toBe(false);
});

it('binds explicitly selected Writer Basic to the real Word view and saves changes as a DOCX copy', async () => {
	const { editor, core, registered } = mount();
	const source = await loadDocument(await buildBasicDocument());
	editor.setLoadedDocument(source);
	expect(registered).toHaveBeenLastCalledWith({ basic: 'text', bytes: source.basicSource });
	const objects = new VbaHostObjects();
	const options = documentVbaHost(core, undefined, 'writer')(objects);
	const project = await inspectBasicVbaProject(source.basicSource!(), 'text', [
		{ name: 'Entry' },
		{ library: 'Reports', name: 'Helpers' },
	]);
	const runner = new VbaRunner({
		objects,
		start: worker,
	});
	const text = () => core.view!.state.doc.textContent;
	try {
		expect(
			(await runner.load({ ...options, modules: project.runnableModules() })).diagnostics,
		).toEqual([]);
		expect(text()).toBe('Hello');
		expect(await runner.run('Entry.Greet')).toMatchObject({ ok: true });
		expect(text()).toBe('Hello Writer');
		expect(editor.dirty).toBe(true);
		const saved = await editor.saveBytes();
		const copy = await loadDocx(saved);
		expect(copy.basicSource).toBeUndefined();
		expect(copy.vba?.hasProject).not.toBe(true);
		expect(modelToDoc(copy.model).textContent).toBe('Hello Writer');
		editor.readOnly = true;
		expect(await runner.run('Helpers.ReplaceGreeting')).toMatchObject({
			ok: false,
			error: { number: 70 },
		});
		expect(text()).toBe('Hello Writer');
		editor.readOnly = false;
		expect(await runner.run('Helpers.ReplaceGreeting')).toMatchObject({ ok: true });
		expect(text()).toBe('Hello VBA');
		await editor.load(saved);
		expect(await runner.run('Entry.Greet')).toMatchObject({ ok: false, error: { number: 424 } });
		expect(text()).toBe('Hello Writer');
	} finally {
		runner.dispose();
	}
});

it('asks for a Writer module, then separate consent and an explicit Run on the selected entry', async () => {
	const start = vi
		.spyOn(sandbox, 'createVbaSandboxChannel')
		.mockImplementation(async () => worker());
	const { editor, core } = mount();
	await editor.load(await buildBasicDocument(), 'Hello.odt');
	const root = editor.shadowRoot!;
	const text = () => core.view!.state.doc.textContent;
	const picker = () => root.querySelector('office-ui-vba-basic-picker')?.shadowRoot;
	expect(picker()).toBeUndefined();
	const open = core.vba.open('macros');
	await expect.poll(() => picker()?.querySelector('input[type="checkbox"]')).toBeTruthy();
	const boxes = [...picker()!.querySelectorAll<HTMLInputElement>('input[type="checkbox"]')];
	expect(boxes.map((b) => b.checked)).toEqual([false, false]);
	const entry = boxes.find((box) =>
		(box.getAttribute('aria-label') ?? box.closest('label')?.textContent)?.includes(
			'Standard.Entry',
		),
	);
	entry!.click();
	const advance = [...picker()!.querySelectorAll('button')].find(
		(button) => button.textContent?.trim() === 'Continue',
	);
	await expect.poll(() => advance!.disabled).toBe(false);
	advance!.click();
	await open;
	const macros = () => root.querySelector<OfficeUiVbaMacrosDialog>('office-ui-vba-macros-dialog');
	await expect
		.poll(() => macros()?.model.macros.map((m) => m.qualifiedName))
		.toEqual(['Entry.Greet']);
	expect(macros()!.model.canRun).toBe(false);
	expect(macros()!.model.canEdit).toBe(false);
	expect(start).not.toHaveBeenCalled();
	root
		.querySelector('office-ui-vba-trust-bar')!
		.dispatchEvent(new CustomEvent(VBA_TRUST_EVENTS.enable));
	await expect.poll(() => macros()?.model.canRun).toBe(true);
	expect(start).not.toHaveBeenCalled();
	expect(text()).toBe('Hello');
	macros()!.dispatchEvent(
		new CustomEvent(VBA_MACROS_EVENTS.run, { detail: { macro: macros()!.model.macros[0] } }),
	);
	await expect.poll(text).toBe('Hello Writer');
	expect(start).toHaveBeenCalledTimes(1);
	const copy = await editor.saveBytes();
	await editor.load(copy, 'Hello.docx');
	expect(text()).toBe('Hello Writer');
	expect(root.querySelector('office-ui-vba-trust-bar')).toBeNull();
});
