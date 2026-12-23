// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import type { VisioDocument } from 'ooxml-core/visio';
import { demoDocument } from 'ooxml-core/visio/ui';
import { mountViewer } from './binding';

afterEach(() => {
	vi.restoreAllMocks();
	document.body.replaceChildren();
});

function open() {
	const host = document.createElement('div');
	document.body.append(host);
	const viewer = mountViewer(host, {});
	const root = viewer.element.shadowRoot!;
	return { viewer, input: root.querySelector<HTMLInputElement>('.backstage-file-input')! };
}

it('offers legacy templates next to legacy drawings, and no legacy stencils', () => {
	const { viewer, input } = open();
	const offered = input.accept.split(',');
	expect(offered).toContain('.vsd');
	expect(offered).toContain('.vst');
	expect(offered).not.toContain('.vss');
	viewer.destroy();
});

it('opens a chosen template as the read-only preview a .vsd gets', async () => {
	const { viewer, input } = open();
	const legacy: VisioDocument = { ...structuredClone(demoDocument), format: 'vsd' };
	vi.spyOn(viewer.controller, 'parser').mockResolvedValue(legacy);
	const file = new File([new Uint8Array([0xd0, 0xcf, 0x11, 0xe0])], 'Floor.vst');
	Object.defineProperty(input, 'files', { value: [file], configurable: true });
	input.dispatchEvent(new Event('change'));
	await vi.waitFor(() => expect(viewer.element.fileName).toBe('Floor.vst'));
	await vi.waitFor(() => expect(viewer.controller.state.document?.format).toBe('vsd'));
	expect(viewer.controller.state.edit.sourceAvailable).toBe(false);
	viewer.destroy();
});
