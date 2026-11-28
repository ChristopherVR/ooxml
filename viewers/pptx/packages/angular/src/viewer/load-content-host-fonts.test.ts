/**
 * load-content-host-fonts.test.ts: a loaded deck is shown only once the host fonts (the
 * `fonts` input, bound with `bindHostFonts`) are registered. The loader hands the controller to
 * `prepareDeckWebfonts`, which awaits its `ready` before the slides are committed.
 */
import { DestroyRef, Injector } from '@angular/core';
import { PptxHandler } from 'pptx-viewer-core';
import { describe, expect, it, vi } from 'vitest';

import { LoadContentService } from './load-content.service';
import { ViewerOptionsService } from './viewer-options.service';

async function blankDeck(): Promise<ArrayBuffer> {
	const { handler, data } = await PptxHandler.create({ title: 'Deck', initialSlideCount: 1 });
	const bytes = await handler.save(data.slides);
	handler.dispose();
	return bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
}

function loader(): LoadContentService {
	const injector = Injector.create({
		providers: [
			{ provide: DestroyRef, useValue: { onDestroy: () => () => {} } },
			{ provide: ViewerOptionsService, useClass: ViewerOptionsService },
			{ provide: LoadContentService, useClass: LoadContentService },
		],
	});
	return injector.get(LoadContentService);
}

describe('load() and the host fonts', () => {
	it('waits for the host fonts to settle before showing the deck', async () => {
		const service = loader();
		let settle!: () => void;
		const pending = new Promise<void>((resolve) => {
			settle = resolve;
		});
		const reads = vi.fn();
		service.bindHostFonts(() => ({
			get ready() {
				reads();
				return pending;
			},
		}));
		const loading = service.load(await blankDeck());
		await vi.waitFor(() => expect(reads).toHaveBeenCalled());
		await new Promise((resolve) => setTimeout(resolve, 20));
		expect(service.slides(), 'not shown before the faces are registered').toHaveLength(0);

		settle();
		await loading;
		expect(service.slides()).toHaveLength(1);
	});
});
