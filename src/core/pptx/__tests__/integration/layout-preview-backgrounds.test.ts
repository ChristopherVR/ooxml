import JSZip from 'jszip';
import { afterEach, describe, expect, it } from 'vitest';

import { PptxHandler } from '../../core/PptxHandler';
import { buildLayoutBackgroundsDeck, LAYOUT_BACKGROUNDS } from '../fixtures/layout-backgrounds';

function arrayBuffer(bytes: Uint8Array): ArrayBuffer {
	return bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
}

async function imageBytes(url: string | undefined): Promise<Uint8Array> {
	expect(url).toBeTruthy();
	return new Uint8Array(await (await fetch(url!)).arrayBuffer());
}

describe('layout preview backgrounds', () => {
	const handlers: PptxHandler[] = [];
	afterEach(() => {
		for (const handler of handlers.splice(0)) handler.dispose();
	});

	async function load(): Promise<{ handler: PptxHandler; zip: JSZip }> {
		const bytes = await buildLayoutBackgroundsDeck();
		const handler = new PptxHandler();
		handlers.push(handler);
		await handler.load(arrayBuffer(bytes));
		return { handler, zip: await JSZip.loadAsync(bytes) };
	}

	it('paints a layout picture, inherits the master picture, and keeps a layout solid fill', async () => {
		const { handler, zip } = await load();
		const media = (name: string) => zip.file(`ppt/media/${name}`)!.async('uint8array');

		const own = await handler.getLayoutPreview(LAYOUT_BACKGROUNDS.ownPicture.path);
		expect(await imageBytes(own?.backgroundImage)).toEqual(await media('layout-background.png'));

		const inherited = await handler.getLayoutPreview(LAYOUT_BACKGROUNDS.inheritedPicture.path);
		expect(await imageBytes(inherited?.backgroundImage)).toEqual(
			await media('master-background.png'),
		);

		const solid = await handler.getLayoutPreview(LAYOUT_BACKGROUNDS.solid.path);
		expect(solid?.backgroundImage).toBeUndefined();
		expect(solid?.backgroundColor?.toUpperCase()).toBe('#FFFF00');
	});

	it('carries a layout gradient or pattern instead of the master picture', async () => {
		const { handler } = await load();

		const gradient = await handler.getLayoutPreview(LAYOUT_BACKGROUNDS.gradient.path);
		expect(gradient?.backgroundImage).toBeUndefined();
		expect(gradient?.backgroundGradient).toMatch(/^linear-gradient\(/u);
		expect(gradient?.backgroundGradient?.toUpperCase()).toContain('#FF0000');

		const pattern = await handler.getLayoutPreview(LAYOUT_BACKGROUNDS.pattern.path);
		expect(pattern?.backgroundImage).toBeUndefined();
		expect(pattern?.backgroundPattern?.preset).toBe('pct20');
		expect(pattern?.backgroundPattern?.bgColor?.toUpperCase()).toBe('#FFEEDD');
	});
});
