// A page with filtered pictures and a stand-in for the worker, for the tests of what shows them.
import { vi } from 'vitest';
import type { VisioDocument, VisioImage } from 'ooxml-core/visio';
import { demoDocument } from 'ooxml-core/visio/ui';
import type { PictureFilterRequest, PictureFilterResponse } from './picture-filter-worker';
import { rasterFixture } from './__fixtures__/raster-fixtures.mjs';

/** Records what the page asks for; a test answers. */
export class FakeWorker {
	static all: FakeWorker[] = [];
	onmessage?: (event: { data: PictureFilterResponse }) => void;
	onerror?: (event: Event) => void;
	sent: PictureFilterRequest[] = [];
	terminated = false;
	constructor() {
		FakeWorker.all.push(this);
	}
	postMessage(request: PictureFilterRequest) {
		this.sent.push(request);
	}
	terminate() {
		this.terminated = true;
	}
	answer(data: PictureFilterResponse = filtered()) {
		this.onmessage!({ data });
	}
}
/** What the worker makes of the picture: other bytes of an equally valid file. */
export const filtered = (size = 200) =>
	rasterFixture('image/png', size) as NonNullable<PictureFilterResponse>;
export const requests = () => FakeWorker.all.flatMap((worker) => worker.sent);
export const settle = () => new Promise((resolve) => setTimeout(resolve));

export function drawing(...pictures: Partial<VisioImage>[]): VisioDocument {
	const model = structuredClone(demoDocument) as VisioDocument;
	const page = model.pages[0]!;
	const [shape] = page.shapes;
	page.shapes = pictures.map((over, index) => ({
		...shape!,
		children: [],
		id: String(index + 1),
		image: { ...rasterFixture(), x: 0, y: 0, width: 1, height: 1, ...over } as VisioImage,
	}));
	page.connectors = [];
	model.pages = [page];
	return model;
}
/** The drawing as an edit leaves it: read again, into new arrays. */
export const reread = (model: VisioDocument): VisioDocument => ({
	...model,
	pages: model.pages.map((page) => ({
		...page,
		shapes: page.shapes.map((shape) => ({
			...shape,
			image: { ...shape.image!, bytes: Uint8Array.from(shape.image!.bytes) },
		})),
	})),
});

/** Object URLs made and given back since `stubFiltering`. */
export const created: string[] = [];
export const revoked: string[] = [];
export function stubFiltering(): void {
	created.length = revoked.length = 0;
	FakeWorker.all = [];
	vi.stubGlobal('Worker', FakeWorker);
	vi.stubGlobal('OffscreenCanvas', class {});
	vi.stubGlobal(
		'URL',
		Object.assign(class extends URL {}, {
			createObjectURL: () => {
				created.push(`blob:${created.length + 1}`);
				return created.at(-1)!;
			},
			revokeObjectURL: (url: string) => revoked.push(url),
		}),
	);
}
