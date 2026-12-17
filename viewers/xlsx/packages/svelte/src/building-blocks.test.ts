// @vitest-environment jsdom
import { expect, it, vi } from 'vitest';
import { nativeBuildingBlockContract } from '../../../scripts/native-building-block-contract';
it('svelte composes native controls with reactive inputs and engine lifecycle', async () => {
	expect.hasAssertions();
	await nativeBuildingBlockContract('svelte');
}, 30000);

it('useViewerBuildingBlocks exposes the engine state as runes', async () => {
	const { mount, unmount, flushSync } = await import('svelte');
	const { createWorkbook } = await import('@christophervr/xlsx-core');
	const { default: Host } = await import('./RunesBlocks.fixture.svelte');
	const target = document.body.appendChild(document.createElement('div'));
	const props = { workbook: createWorkbook(), canEdit: true };
	const host = mount(Host, { target, props });
	const text = () => target.querySelector('[data-testid="state"]')?.textContent?.trim();
	await vi.waitFor(() => expect(text()).toBe('editable ok'));
	(host as { lock(): void }).lock();
	flushSync();
	await vi.waitFor(() => expect(text()).toBe('locked read-only'));
	unmount(host);
	target.remove();
});
