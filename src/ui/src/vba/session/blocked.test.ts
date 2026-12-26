import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import type { ActiveContentCustomization } from 'ooxml-core/embedding';
import { afterEach, expect, it } from 'vitest';
import { testVbaWorker } from '../__fixtures__/worker';
import {
	VBA_EDITOR_EVENTS,
	VBA_TRUST_EVENTS,
	type OfficeUiVbaEditor,
	type OfficeUiVbaMacrosDialog,
	type OfficeUiVbaTrustBar,
} from '../index';
import { VbaDocumentSession } from './index';

const fixture = new Uint8Array(readFileSync(resolve('../core/vba/__fixtures__/vba-excel.xlsm')));
let session: VbaDocumentSession;
afterEach(() => {
	session?.dispose();
	document.body.replaceChildren();
});

/** A workbook whose session reads `host.content` as the editors read their customization. */
async function open(content: ActiveContentCustomization) {
	const host = { content };
	const seen = { starts: 0, notices: [] as string[] };
	const notices = document.createElement('div');
	document.body.append(notices);
	session = new VbaDocumentSession({
		product: 'excel',
		appName: 'Microsoft Excel',
		dialogs: document.body,
		notices,
		fileName: () => 'Book.xlsm',
		locale: () => 'en',
		readOnly: () => false,
		activeContent: () => host.content,
		onChange: () => undefined,
		onNotice: (text) => seen.notices.push(text),
		startWorker: () => {
			seen.starts++;
			return testVbaWorker();
		},
	});
	await session.load(fixture);
	session.openMacros();
	const dialog = document.querySelector<OfficeUiVbaMacrosDialog>('office-ui-vba-macros-dialog')!;
	const bar = () => notices.querySelector<OfficeUiVbaTrustBar>('office-ui-vba-trust-bar')!;
	const enable = () => bar().dispatchEvent(new CustomEvent(VBA_TRUST_EVENTS.enable));
	return { host, seen, dialog, bar, enable };
}

const BLOCKED = 'Macros are blocked because this file came from an untrusted source.';

it('never enables macros in a file the host says came from the internet', async () => {
	const { seen, dialog, bar, enable } = await open({ fileOrigin: 'internet' });
	expect(bar().model.kind).toBe('internet');
	const button = bar().shadowRoot!.querySelector('office-ui-message-bar')!.shadowRoot!;
	expect(button.querySelector('button.action')).toBeNull();
	for (const each of document.querySelectorAll('office-ui-vba-trust-bar'))
		each.dispatchEvent(new CustomEvent(VBA_TRUST_EVENTS.enable));
	enable();
	expect(dialog.model.canRun).toBe(false);
	expect(dialog.model.disabledReason).toBe(BLOCKED);
	const macro = dialog.model.macros[0]!;
	expect(session.runAssignedMacro(macro.qualifiedName)).toBe(true);
	expect(seen.notices).toEqual([BLOCKED]);
	session.openEditor();
	document.querySelector<OfficeUiVbaEditor>('office-ui-vba-editor')!.dispatchEvent(
		new CustomEvent(VBA_EDITOR_EVENTS.run, {
			detail: { module: macro.module, procedure: macro.name },
		}),
	);
	await Promise.resolve();
	expect(seen.starts).toBe(0);
	// Reading and editing the code stay possible, as in Office.
	expect(dialog.model.canEdit).toBe(true);
});

it('checks the origin again when the user enables a file that was not marked before', async () => {
	const { host, dialog, bar, enable } = await open({ fileOrigin: 'local' });
	expect(bar().model.kind).toBe('disabled');
	host.content = { fileOrigin: 'internet' };
	enable();
	expect(dialog.model.canRun).toBe(false);
	expect(bar().model.kind).toBe('internet');
	host.content = {};
	enable();
	await expect.poll(() => dialog.model.canRun).toBe(true);
});

it('withdraws the consent of a file that the host marks after it was enabled', async () => {
	const { host, seen, dialog, bar, enable } = await open({});
	enable();
	await expect.poll(() => dialog.model.canRun).toBe(true);
	const macro = dialog.model.macros[0]!.qualifiedName;
	const starts = seen.starts;
	host.content = { fileOrigin: 'internet' };
	expect(session.buttonMacros()).toBeUndefined();
	expect(session.workbookEventsEnabled).toBe(false);
	// A blocked project has no say in closing or saving.
	expect(await session.workbookEvent({ kind: 'BeforeClose' })).toBe(true);
	expect(session.runAssignedMacro(macro)).toBe(true);
	expect(seen.notices).toEqual([BLOCKED]);
	expect(bar().model.kind).toBe('internet');
	expect(dialog.model.canRun).toBe(false);
	await new Promise((resolve) => setTimeout(resolve, 20));
	expect(seen.starts).toBe(starts);
	// The host's second thought is no consent of the user.
	host.content = {};
	expect(session.runAssignedMacro(macro)).toBe(true);
	expect(dialog.model.canRun).toBe(false);
});
