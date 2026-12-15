// @vitest-environment jsdom
import { MessageChannel } from 'node:worker_threads';
import { afterEach, expect, it, vi } from 'vitest';
import { PptxHandler, getElementTextContent } from 'ooxml-core/pptx';
import { startVbaWorker, type VbaWorkerEndpoint } from 'ooxml-core/vba/worker';
import {
	VbaHostObjects,
	VbaRunner,
	inspectBasicVbaProject,
	type VbaWorkerChannel,
} from 'ooxml-core/vba/run';
import { buildBasicPresentation } from '../../../../core/vba/test-support/basic-presentation';
import { VBA_TRUST_EVENTS, VBA_MACROS_EVENTS, type OfficeUiVbaMacrosDialog } from '../../vba/index';
import * as sandbox from '../../vba/host/index';
import { requestVbaCommand } from '../../vba/commands';
import { mountPowerPointVba, presentationOfficeHost } from './vba-session';
import { prepareElementUpdateBatch, type ElementUpdate } from './element-update-batch';
import { saveDeckWithPassword } from './deck-save-encryption';
import { presentationCopies } from './vba-save';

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
const handlers: PptxHandler[] = [];
afterEach(() => {
	vi.restoreAllMocks();
	for (const h of handlers.splice(0)) h.dispose();
	document.body.replaceChildren();
});

async function deck() {
	const handler = new PptxHandler();
	handlers.push(handler);
	const loaded = await handler.load(new Uint8Array(await buildBasicPresentation()).buffer);
	let slides = loaded.slides;
	const options = {
		name: () => 'Example.odp',
		slides: () => slides,
		locale: () => 'en',
		onChange: () => {},
		readOnly: () => false,
		async updateElements(updates: readonly ElementUpdate[], mayCommit: () => boolean) {
			if (!mayCommit()) throw new Error('No longer editable.');
			slides = prepareElementUpdateBatch(slides, updates) ?? slides;
		},
	};
	return { handler, options, title: () => getElementTextContent(slides[0]!.elements[0]!) };
}

it('requires explicit Impress module selection, consent and invocation, saving edits as a separate .pptx', async () => {
	const { handler, options, title } = await deck();
	const start = vi
		.spyOn(sandbox, 'createVbaSandboxChannel')
		.mockImplementation(async () => worker());
	const host = document.createElement('div');
	document.body.append(host);
	const mounted = mountPowerPointVba(host, options);
	try {
		mounted.document(handler);
		expect(host.querySelector('office-ui-vba-trust-bar')).toBeNull();
		expect(title()).toBe('Hello');
		requestVbaCommand(host, 'macros');
		const picker = () => host.querySelector('office-ui-vba-basic-picker')?.shadowRoot;
		await expect.poll(() => picker()?.querySelector('input')).toBeTruthy();
		const boxes = [...picker()!.querySelectorAll<HTMLInputElement>('input[type=checkbox]')];
		expect(boxes.map((box) => box.checked)).toEqual([false, false]);
		boxes.find((box) => box.closest('label')?.textContent?.includes('Standard.Entry'))!.click();
		const go = picker()!.querySelector<HTMLButtonElement>('button.primary')!;
		await expect.poll(() => go.disabled).toBe(false);
		go.click();
		const macros = () => host.querySelector<OfficeUiVbaMacrosDialog>('office-ui-vba-macros-dialog');
		await expect
			.poll(() => macros()?.model.macros.map((m) => m.qualifiedName))
			.toEqual(['Entry.Greet']);
		expect(macros()!.model.canRun).toBe(false);
		expect(macros()!.model.canEdit).toBe(false);
		host
			.querySelector('office-ui-vba-trust-bar')!
			.dispatchEvent(new CustomEvent(VBA_TRUST_EVENTS.enable));
		await expect.poll(() => macros()?.model.canRun).toBe(true);
		expect(start).not.toHaveBeenCalled();
		macros()!.dispatchEvent(
			new CustomEvent(VBA_MACROS_EVENTS.run, { detail: { macro: macros()!.model.macros[0] } }),
		);
		await expect.poll(title).toBe('Hello Impress');
		expect(start).toHaveBeenCalledTimes(1);
		const copy = await saveDeckWithPassword(handler, options.slides(), undefined, undefined);
		expect(presentationCopies.has(copy)).toBe(true);
		// Reusing the handler still changes the loaded package and revokes consent.
		const result = await handler.load(new Uint8Array(copy).buffer);
		expect(handler.getBasicSource()).toBeUndefined();
		expect(handler.getVbaProject()).toBeUndefined();
		expect(getElementTextContent(result.slides[0]!.elements[0]!)).toBe('Hello Impress');
		mounted.document(handler);
		expect(host.querySelector('office-ui-vba-trust-bar')).toBeNull();
		requestVbaCommand(host, 'macros');
		await expect.poll(() => macros()?.model.macros).toEqual([]);
		expect(picker()).toBeUndefined();
	} finally {
		mounted.dispose();
	}
});

it('keeps read-only and stale Impress shapes protected', async () => {
	const { handler, options, title } = await deck();
	const controller = new AbortController();
	const objects = new VbaHostObjects();
	const host = await presentationOfficeHost(
		{ ...options, readOnly: () => true },
		controller.signal,
		true,
	);
	const project = await inspectBasicVbaProject(handler.getBasicSource()!, 'presentation', [
		{ name: 'Entry' },
	]);
	const runner = new VbaRunner({ objects, start: worker });
	try {
		expect(
			(await runner.load({ ...host(objects), modules: project.runnableModules() })).diagnostics,
		).toEqual([]);
		expect(await runner.run('Entry.Greet')).toMatchObject({ ok: false, error: { number: 70 } });
		controller.abort();
		expect(await runner.run('Entry.Greet')).toMatchObject({ ok: false, error: { number: 424 } });
		expect(title()).toBe('Hello');
	} finally {
		runner.dispose();
	}
});
