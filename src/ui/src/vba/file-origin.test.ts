// @vitest-environment jsdom
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { afterEach, expect, it } from 'vitest';
import { registerDocxEditor } from '../docx/index';
import { registerVisioViewer } from '../visio/index';
import { defineXlsxEditor } from '../xlsx/index';
import type { OfficeUiVbaTrustBar } from './index';

const file = (name: string) =>
	new Uint8Array(readFileSync(resolve('../core/vba/__fixtures__', name)));
afterEach(() => document.body.replaceChildren());

type Origin = { activeContent: { fileOrigin: 'internet' } } | null;
type Editor = HTMLElement & {
	customization: Origin;
	load(bytes: Uint8Array, name: string): Promise<unknown>;
};

async function kindIn(root: ParentNode) {
	const bar = () => root.querySelector<OfficeUiVbaTrustBar>('office-ui-vba-trust-bar');
	await expect.poll(bar, { timeout: 10_000 }).not.toBeNull();
	return bar()!.model.kind;
}

/** Each editor hands its `customization.activeContent` to the one shared macro session. */
it.each([
	['xlsx-editor', defineXlsxEditor, 'vba-excel.xlsm'],
	['docx-editor', registerDocxEditor, 'vba-word.docm'],
	['visio-viewer', registerVisioViewer, 'vba-visio.vsdm'],
] as const)('%s blocks a file its host marks as from the internet', async (tag, register, name) => {
	register();
	const open = async (customization: Origin) => {
		const editor = document.createElement(tag) as unknown as Editor;
		editor.customization = customization;
		document.body.append(editor);
		await editor.load(file(name), name);
		return kindIn(editor.shadowRoot!);
	};
	expect(await open({ activeContent: { fileOrigin: 'internet' } })).toBe('internet');
	document.body.replaceChildren();
	expect(await open(null)).toBe('disabled');
});
