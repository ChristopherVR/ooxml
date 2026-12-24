/** Everything the vanilla viewer mounts on the page names the viewer's display language. */
import path from 'node:path';

import { afterEach, describe, expect, it } from 'vitest';

import { pageOverlaysIn } from '../../../../../scripts/page-overlays.mjs';
import { openAutosaveRecoveryDialog } from '../autosave/autosave-recovery-dialog';
import { createTranslator } from '../i18n';
import { promptKeepAnnotations } from '../presentation-annotations/keep-annotations-dialog';
import { buildViewerCss } from '../styles/css';
import { openFileInfoDialogShell } from './file-info-dialog-shell';
import { createParityDialogShell } from './parity-dialog-shell';
import { mountPortal } from './portal';

afterEach(() => document.body.replaceChildren());

const languages = () =>
	Array.from(document.body.children, (el) => el.getAttribute('data-office-language'));

describe('overlays outside the viewer root', () => {
	const t = createTranslator('ja');

	it.each<[string, () => unknown]>([
		['a parity dialog and its backdrop', () => createParityDialogShell(document, t, 'x')],
		['a File Info dialog', () => openFileInfoDialogShell(document, t, 'x')],
		['the exit prompt of a show', () => promptKeepAnnotations(document, t, 1, 1)],
		[
			'the crash-recovery prompt',
			() =>
				openAutosaveRecoveryDialog(document, t, {
					titleKey: 'a',
					messageKey: 'b',
					ageKey: 'c',
					discardKey: 'd',
					restoreKey: 'e',
				} as Parameters<typeof openAutosaveRecoveryDialog>[2]),
		],
	])('marks %s', (_name, open) => {
		open();
		expect(languages().length).toBeGreaterThan(0);
		expect(new Set(languages())).toStrictEqual(new Set(['ja']));
	});

	it('takes the language of the viewer in use when the translator names none', () => {
		const root = document.createElement('div');
		root.dataset.officeLanguage = 'ko';
		document.body.append(root);
		const overlay = document.createElement('div');
		mountPortal(document, (key) => key, overlay);
		expect(overlay.dataset.officeLanguage).toBe('ko');
	});

	it('gives them the interface font, which they cannot inherit from the viewer', () => {
		expect(buildViewerCss()).toMatch(
			/\.pptxv-parity-dialog, \.pptxv-modal-backdrop, \.pptxv-info-overlay \{[^}]*font-family: var\(--_pptx-font/u,
		);
	});

	it('is the only way onto the page, but for file inputs and the options dialog', () => {
		// The options dialog changes the language while it is open, so it marks itself on each sync.
		expect(pageOverlaysIn(path.resolve(import.meta.dirname, '../..'))).toStrictEqual([
			'viewer/editor/editor-insert-media.ts: input',
			'viewer/editor/editor-insert.ts: input',
			'viewer/ui/portal.ts: portals',
			'viewer/ui/settings-dialog.ts: dialog',
		]);
	});
});
