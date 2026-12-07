import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { MessageChannel } from 'node:worker_threads';
import { readVbaProject, saveVbaProject } from 'ooxml-core/vba';
import { startVbaWorker, type VbaWorkerEndpoint } from 'ooxml-core/vba/worker';
import { afterEach, describe, expect, it } from 'vitest';
import {
	VBA_MACROS_EVENTS,
	VBA_TRUST_EVENTS,
	type OfficeUiVbaEditor,
	type OfficeUiVbaMacrosDialog,
} from '../index';
import { VBA_EDITOR_EVENTS } from '../editor/editor-base';
import { VbaDocumentSession } from './index';

const fixture = resolve('../core/vba/__fixtures__/vba-excel.xlsm');
const sessions: VbaDocumentSession[] = [];

afterEach(() => {
	for (const session of sessions.splice(0)) session.dispose();
	document.body.replaceChildren();
});

function mount() {
	let starts = 0;
	let edits = 0;
	const notices = document.createElement('div');
	document.body.append(notices);
	const session = new VbaDocumentSession({
		product: 'excel',
		appName: 'Microsoft Excel',
		dialogs: document.body,
		notices,
		fileName: () => 'Book.xlsm',
		locale: () => 'en',
		readOnly: () => false,
		onChange: () => {
			edits++;
		},
		onNotice: () => undefined,
		startWorker: () => {
			starts++;
			const { port1, port2 } = new MessageChannel();
			startVbaWorker(port2 as unknown as VbaWorkerEndpoint);
			return {
				postMessage: (message) => port1.postMessage(message),
				onMessage: (listener) => {
					port1.on('message', listener);
					return () => {
						port1.off('message', listener);
					};
				},
				terminate: () => {
					port1.close();
					port2.close();
				},
			};
		},
	});
	sessions.push(session);
	return { session, notices, starts: () => starts, edits: () => edits };
}

describe('VBA document sessions', () => {
	it('runs open macros only after enabling the current document', async () => {
		const bytes = new Uint8Array(readFileSync(fixture));
		const read = await readVbaProject(bytes);
		if (read.status !== 'ok') throw new Error('Expected Excel VBA fixture');
		read.project.setModuleCode(
			'Module1',
			'Sub Auto_Open()\r\nDebug.Print "opened"\r\nEnd Sub\r\nSub Hello()\r\nDebug.Print "hello"\r\nEnd Sub\r\n',
		);
		const { bytes: withMacro } = await saveVbaProject(bytes, read.project);
		const { session, notices, starts } = mount();
		await session.load(withMacro);
		session.openMacros();
		session.openEditor();
		const macroDialog = document.querySelector<OfficeUiVbaMacrosDialog>(
			'office-ui-vba-macros-dialog',
		);
		const editor = document.querySelector<OfficeUiVbaEditor>('office-ui-vba-editor');
		expect(macroDialog?.model.canRun).toBe(false);
		const hello = macroDialog?.model.macros.find((macro) => macro.name === 'Hello');
		expect(hello?.qualifiedName).toBe('Module1.Hello');
		macroDialog?.dispatchEvent(
			new CustomEvent(VBA_MACROS_EVENTS.run, { detail: { macro: hello } }),
		);
		expect(starts()).toBe(0);
		const editorTrust = editor?.querySelector('office-ui-vba-trust-bar');
		expect(editorTrust).not.toBeNull();
		editor?.dispatchEvent(
			new CustomEvent(VBA_EDITOR_EVENTS.run, { detail: { module: 'Module1', procedure: 'Hello' } }),
		);
		expect(starts()).toBe(0);
		editorTrust?.dispatchEvent(new CustomEvent(VBA_TRUST_EVENTS.enable));
		await expect.poll(() => editor?.immediateLines.join('\n')).toContain('opened');
		await expect.poll(() => macroDialog?.model.canRun).toBe(true);
		expect(starts()).toBe(1);
		expect(editor?.immediateLines.join('\n')).not.toContain('hello');
		editor?.dispatchEvent(
			new CustomEvent(VBA_EDITOR_EVENTS.run, { detail: { module: 'Module1', procedure: 'Hello' } }),
		);
		await expect.poll(() => editor?.immediateLines.join('\n')).toContain('hello');
		await session.load(withMacro);
		expect(macroDialog?.model.canRun).toBe(false);
		expect(notices.querySelector('office-ui-vba-trust-bar')).not.toBeNull();
		expect(starts()).toBe(1);
	});

	it('saves edited modules and leaves execution disabled', async () => {
		const bytes = new Uint8Array(readFileSync(fixture));
		const { session, edits, starts } = mount();
		await session.load(bytes);
		session.openEditor();
		const source = 'Public Sub Hello()\r\nDebug.Print "edited"\r\nEnd Sub\r\n';
		document
			.querySelector('office-ui-vba-editor')
			?.dispatchEvent(
				new CustomEvent(VBA_EDITOR_EVENTS.sourceChange, { detail: { module: 'Module1', source } }),
			);
		expect(edits()).toBe(1);
		const updated = await session.save(bytes);
		const read = await readVbaProject(updated.bytes);
		expect(
			read.status === 'ok' &&
				read.project.modules().find((module) => module.name === 'Module1')?.code,
		).toBe(source);
		expect(starts()).toBe(0);
	});
});
