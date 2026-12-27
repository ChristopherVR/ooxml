// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import { demoDocument } from 'ooxml-core/visio/ui';
import { mountViewer } from './binding';

afterEach(() => {
	document.body.replaceChildren();
	vi.unstubAllGlobals();
});

it.each([false, true])('reports SVG file errors, with embedding handling: %s', async (handled) => {
	const error = new Error('This drawing could not be downloaded.');
	vi.stubGlobal(
		'URL',
		class extends URL {
			static override createObjectURL(): string {
				throw error;
			}
		},
	);
	const host = document.createElement('div');
	document.body.append(host);
	const { element } = mountViewer(host, { document: demoDocument });
	const reports: unknown[] = [];
	element.addEventListener('document-error', (event) => {
		reports.push((event as CustomEvent<Error>).detail);
		if (handled) event.preventDefault();
	});
	element.openBackstage('export');
	const root = element.shadowRoot!;
	root.querySelector<HTMLButtonElement>('[data-backstage-action="export-svg"]')!.click();
	await vi.waitFor(() => expect(reports).toEqual([error]));
	const status = root.querySelector('[data-status]')!.textContent;
	if (handled) expect(status).not.toContain(error.message);
	else expect(status).toContain(error.message);
});
