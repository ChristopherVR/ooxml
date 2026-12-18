import { readFileSync } from 'node:fs';
import { createWorkbook, saveXlsx } from 'ooxml-core/xlsx';
import { describe, expect, it, vi } from 'vitest';
import { canCollect, closedEditorsAlive } from '../closed-editors.mjs';
import { trackPageListeners } from '../dom-hygiene';

type LoadableEditor = HTMLElement & {
	load(bytes: Uint8Array, fileName: string): Promise<void>;
};

const TIMEOUT = 300_000;
// happy-dom has no `Option`, so the Word and Excel editors cannot mount in it.
const HAS_OPTION = typeof Option === 'function';

/** Adds `tag` to the page, opens `bytes` in it, waits until `painted` is there and removes it. */
async function openAndClose(tag: string, bytes: Uint8Array, fileName: string, painted: string) {
	const editor = document.createElement(tag) as LoadableEditor;
	document.body.append(editor);
	await editor.load(bytes.slice(), fileName);
	await vi.waitFor(() => expect(editor.shadowRoot!.querySelector(painted)).not.toBeNull());
	editor.remove();
	return editor;
}

/** The closed-editor checks, run in each DOM the suite uses (they hold on to different things). */
export function closedEditorTests(): void {
	describe.skipIf(!canCollect())('closed editors are freed', () => {
		it('drops a page listener once its signal aborts', { timeout: TIMEOUT }, async () => {
			const alive = await closedEditorsAlive(async () => {
				const owner = { seen: 0 };
				const events = new AbortController();
				document.addEventListener('pointerdown', () => owner.seen++, { signal: events.signal });
				window.addEventListener('resize', () => owner.seen++, { signal: events.signal });
				events.abort();
				return owner;
			});
			expect(alive).toBe(0);
		});

		it(
			'drops a removed page listener after an earlier file spied on it',
			{
				timeout: TIMEOUT,
			},
			async () => {
				// What an earlier file and Vitest do: spy, restore, tear down, restore all spies again.
				const endEarlierFile = trackPageListeners();
				vi.spyOn(document, 'addEventListener').mockRestore();
				endEarlierFile();
				vi.restoreAllMocks();
				const endThisFile = trackPageListeners();
				const alive = await closedEditorsAlive(async () => {
					const owner = { seen: 0 };
					const listener = () => owner.seen++;
					document.addEventListener('pointerdown', listener);
					document.removeEventListener('pointerdown', listener);
					return owner;
				});
				endThisFile();
				expect(alive).toBe(0);
			},
		);

		it('Visio viewer', { timeout: TIMEOUT }, async () => {
			(await import('./visio/viewer-element')).registerVisioViewer();
			const { createVsdxFixture } = await import('./visio/__fixtures__/fixture.mjs');
			const bytes = new Uint8Array(await createVsdxFixture('Closed'));
			const alive = await closedEditorsAlive(() =>
				openAndClose('visio-viewer', bytes, 'closed.vsdx', '.viewport svg'),
			);
			expect(alive).toBe(0);
		});

		it.skipIf(!HAS_OPTION)('Word editor', { timeout: TIMEOUT }, async () => {
			const bytes = new Uint8Array(readFileSync('../core/docx/__fixtures__/smartart.docx'));
			(await import('./docx/index')).registerDocxEditor();
			// The first diagram waits for this import, which would hold the editor until it arrives.
			await (await import('./docx/smartart-view')).registerSmartArt();
			const alive = await closedEditorsAlive(() =>
				openAndClose('docx-editor', bytes, 'closed.docx', '.ProseMirror p'),
			);
			expect(alive).toBe(0);
		});

		it.skipIf(!HAS_OPTION)('Excel editor', { timeout: TIMEOUT }, async () => {
			(await import('./xlsx/index')).defineXlsxEditor();
			const bytes = new Uint8Array(await saveXlsx(createWorkbook()));
			const alive = await closedEditorsAlive(() =>
				openAndClose('xlsx-editor', bytes, 'closed.xlsx', '[part="grid"]'),
			);
			expect(alive).toBe(0);
		});

		it('Teams app', { timeout: TIMEOUT }, async () => {
			const { defineTeamsApp } = await import('./teams/app/teams-app');
			defineTeamsApp();
			let workspace = 0;
			const alive = await closedEditorsAlive(async () => {
				const app = document.createElement('teams-app');
				app.setAttribute('workspace-id', `closed-${++workspace}`);
				app.setAttribute('user-name', 'Ada');
				app.setAttribute('server-config', JSON.stringify({ mode: 'local', iceServers: [] }));
				document.body.append(app);
				await vi.waitFor(() => expect(app.shadowRoot!.querySelector('.shell')).not.toBeNull());
				app.remove();
				return app;
			});
			expect(alive).toBe(0);
		});
	});
}
