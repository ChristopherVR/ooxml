// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import { demoDocument } from 'ooxml-core/visio/ui';
import { mountViewer } from './binding';

afterEach(() => {
	vi.restoreAllMocks();
	document.body.replaceChildren();
});

it('prints the drawing from a frame that cannot run script', () => {
	const host = document.createElement('div');
	document.body.append(host);
	const viewer = mountViewer(host, { document: demoDocument });
	const element = viewer.element;
	const print = vi.fn();
	// The frame's window prints; its page text is the drawing's own SVG.
	vi.spyOn(window, 'print').mockImplementation(print);
	element.openBackstage('print');
	const action = element.shadowRoot!.querySelector<HTMLElement>('[data-backstage-action="print"]');
	expect(action).not.toBeNull();
	action!.click();
	const frame = document.body.querySelector('iframe');
	expect(frame).not.toBeNull();
	const sandbox = frame!.getAttribute('sandbox') ?? '';
	expect(sandbox.split(/\s+/u)).not.toContain('allow-scripts');
	expect(sandbox.split(/\s+/u)).toEqual(
		expect.arrayContaining(['allow-same-origin', 'allow-modals']),
	);
});
