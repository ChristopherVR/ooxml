// @vitest-environment jsdom
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { PptxHandler } from 'ooxml-core/pptx';
import { afterEach, expect, it } from 'vitest';
import type { OfficeUiVbaTrustBar } from '../../vba/index';
import { mergeCustomization } from './customization/customization-merge';
import { resolveCustomization } from './customization/customization-resolve';
import { mountPowerPointVba } from './vba-session';

const cleanup: (() => void)[] = [];
afterEach(() => {
	for (const undo of cleanup.splice(0)) undo();
	document.body.replaceChildren();
});

it.each([
	['internet', { activeContent: { fileOrigin: 'internet' } }],
	['disabled', undefined],
] as const)('a presentation opens under the %s bar', async (kind, customization) => {
	const handler = new PptxHandler();
	const bytes = readFileSync(resolve('../core/vba/__fixtures__/vba-powerpoint.pptm'));
	const { slides } = await handler.load(new Uint8Array(bytes).buffer);
	const host = document.createElement('div');
	document.body.append(host);
	const mounted = mountPowerPointVba(host, {
		name: () => 'Deck.pptm',
		locale: () => 'en',
		readOnly: () => false,
		slides: () => slides,
		activeContent: () => resolveCustomization(customization).activeContent,
		onChange: () => {},
	});
	cleanup.push(() => {
		mounted.dispose();
		handler.dispose();
	});
	mounted.document(handler);
	const bar = () => host.querySelector<OfficeUiVbaTrustBar>('office-ui-vba-trust-bar');
	await expect.poll(bar, { timeout: 10_000 }).not.toBeNull();
	expect(bar()!.model.kind).toBe(kind);
});

it('merges activeContent field by field, as the other sections', () => {
	const merged = mergeCustomization(
		{ activeContent: { fileOrigin: 'internet' } },
		{ activeContent: { linkedMacros: false } },
	);
	expect(resolveCustomization(merged).activeContent).toEqual({
		fileOrigin: 'internet',
		linkedMacros: false,
	});
});
