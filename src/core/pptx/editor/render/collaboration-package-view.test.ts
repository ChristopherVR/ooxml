import { describe, expect, it, vi } from 'vitest';
import type { PptxSlide } from 'ooxml-core/pptx';

import { createPackageCollaboration } from './collaboration-package';

const path = 'ppt/media/source.png';
const url = 'data:image/png;base64,AQID';
const file = new Uint8Array();
const slide = (id: string, value?: string) =>
	({
		id,
		elements: [{ id: 'picture', type: 'picture', imagePath: path, imageData: value }],
		backgroundImagePath: path,
		notesShapes: [{ id: 'notes', type: 'picture', imagePath: path }],
	}) as unknown as PptxSlide;

function deferred<T>() {
	let resolve!: (value: T) => void;
	const promise = new Promise<T>((done) => {
		resolve = done;
	});
	return { promise, resolve };
}

describe('package picture view for one load', () => {
	it('coalesces reads for the canvas and slide strip without changing the editable model', async () => {
		const request = deferred<string>();
		const load = vi.fn(() => request.promise);
		const { resolveDisplay: display } = createPackageCollaboration(file, load);
		const original = [slide('s1'), slide('s2')];
		const canvas = display(original.slice(0, 1));
		const strip = display(original);
		await Promise.resolve();
		expect(load.mock.calls).toEqual([[path]]);
		request.resolve(url);
		const [active, all] = await Promise.all([canvas, strip]);
		expect(all[0]).toEqual(active[0]);
		for (const resolved of all) {
			expect(resolved.backgroundImage).toBe(url);
			expect(resolved.elements[0]).toMatchObject({ imageData: url });
			expect(resolved.notesShapes?.[0]).toMatchObject({ imageData: url });
		}
		expect(original[0]?.backgroundImage).toBeUndefined();
		expect(original[0]?.elements[0]).toMatchObject({ imageData: undefined });
		expect(original[0]?.notesShapes?.[0]).not.toHaveProperty('imageData');
	});

	it('does not paint an obsolete model or update a disposed surface', async () => {
		const request = deferred<string>();
		const media = createPackageCollaboration(file, () => request.promise);
		const canvas = vi.fn();
		const strip = vi.fn();
		const canvasView = media.bindDisplay(canvas);
		const stripView = media.bindDisplay(strip);
		const original = [slide('original')];
		const obsolete = canvasView.show(original);
		const pendingStrip = stripView.show(original);
		const removed = [
			{ ...slide('empty'), elements: [], notesShapes: undefined, backgroundImagePath: undefined },
		];
		await canvasView.show(removed);
		stripView.dispose();
		request.resolve(url);
		await Promise.all([obsolete, pendingStrip]);
		expect(canvas.mock.calls).toEqual([[removed]]);
		expect(strip).not.toHaveBeenCalled();
	});

	it('keeps misses in one load and never replaces an upload token with a package picture', async () => {
		const load = vi.fn().mockRejectedValue(new Error('part absent'));
		const { resolveDisplay: display } = createPackageCollaboration(file, load);
		const pending = slide('pending', `ooxml-media:${'a'.repeat(32)}`);
		const input = [slide('s1'), pending];
		expect(await display(input)).toEqual(input);
		expect(await display(input)).toEqual(input);
		expect(load).toHaveBeenCalledTimes(1);
		const reopen = createPackageCollaboration(file, async () => url);
		const reopened = await reopen.resolveDisplay(input);
		expect(reopened[0]?.backgroundImage).toBe(url);
		expect(reopened[1]?.elements[0]).toBe(pending.elements[0]);
	});
});
