import { demoDocument } from 'ooxml-core/visio/ui';
import { expect, it } from 'vitest';
import { exportPagePng, rasterSize } from './viewer-export';

/** A document whose pictures load at once; `drawn` is what they were loaded from. */
function picturesOf() {
	const drawn: Blob[] = [];
	class Picture {
		onload: (() => void) | undefined;
		set src(_url: string) {
			this.onload?.();
		}
	}
	const canvas = {
		getContext: () => ({ fillRect() {}, drawImage() {} }),
		toBlob: (done: (blob: Blob) => void) => done(new Blob()),
	};
	const URL = { createObjectURL: (blob: Blob) => `blob:${drawn.push(blob)}`, revokeObjectURL() {} };
	const doc = { defaultView: { URL, Image: Picture }, createElement: () => canvas };
	return { doc: doc as unknown as Document, drawn };
}

it('draws no solid line of a PNG thinner than a pixel of it', async () => {
	const model = structuredClone(demoDocument);
	const page = model.pages[0]!;
	for (const shape of page.shapes) shape.style.lineWidth = 0.0001;
	const { doc, drawn } = picturesOf();
	await exportPagePng(doc, model, 0);
	const text = await new Promise<string>((resolve) => {
		const reader = new FileReader();
		reader.onload = () => resolve(String(reader.result));
		reader.readAsText(drawn[0]!);
	});
	const svg = new DOMParser().parseFromString(text, 'image/svg+xml');
	const pixel = page.width / rasterSize(page.width, page.height).width;
	const widths = [...svg.querySelectorAll('path[stroke]:not([stroke="none"], [stroke-dasharray])')]
		.map((path) => Number(path.getAttribute('stroke-width')))
		.filter((width) => width < 0.02);
	expect(widths.length).toBeGreaterThan(0);
	for (const width of widths) expect(width).toBeCloseTo(pixel, 6);
});
