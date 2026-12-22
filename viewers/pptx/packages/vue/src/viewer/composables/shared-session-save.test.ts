/** A save of a deck open in a shared session says so (`PptxHandlerSaveOptions.sharedSession`). */
import { PptxHandler } from 'pptx-viewer-core';
import { describe, expect, it, vi } from 'vitest';
import { effectScope } from 'vue';

import { useLoadContent } from './useLoadContent';

describe('saving in a shared session', () => {
	it('reads the flag at save time', async () => {
		const { handler, data } = await PptxHandler.create({ initialSlideCount: 1 });
		const bytes = await handler.save(data.slides);
		handler.dispose();
		const scope = effectScope();
		try {
			await scope.run(async () => {
				let shared = true;
				const deck = useLoadContent(() => bytes, { isSharedSession: () => shared });
				await vi.waitFor(() => expect(deck.handler.value).not.toBeNull());
				await vi.waitFor(() => expect(deck.loading.value).toBeFalsy());
				const save = vi.spyOn(deck.handler.value!, 'save');
				await deck.saveAs('pptx');
				shared = false;
				await deck.saveAs('pptx');
				expect(save.mock.calls[0]![1]).toMatchObject({ sharedSession: true });
				expect(save.mock.calls[1]![1]).not.toHaveProperty('sharedSession');
			});
		} finally {
			scope.stop();
		}
	}, 30_000);
});
