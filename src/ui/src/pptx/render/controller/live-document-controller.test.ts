/** When the live changes of the open presentation run, whatever the viewer is made with. */
import { expect, it, vi } from 'vitest';

import { createLiveDocumentController, type LiveDocumentHost } from './live-document-controller';

function setup(live: object | undefined) {
	const fields = vi.fn(() => ({ slides: [], templates: {} }));
	const isDirty = vi.fn(() => false);
	const host = {
		handler: () => null,
		fields,
		sources: () => [],
		isDirty,
		view: () => ({
			storage: { save: vi.fn(), live },
			fileName: 'Deck.pptx',
			isNew: false,
			isLoaded: true,
			isShared: false,
			isProtected: false,
			canEdit: true,
			isEnabled: true,
		}),
	} as unknown as LiveDocumentHost;
	return { controller: createLiveDocumentController(host), fields, isDirty };
}

it('reads the presentation also while it loads, so that a reactive scope sees its first edit', () => {
	const { controller, fields, isDirty } = setup({ start: vi.fn() });
	controller.loading();
	controller.sync();
	expect(fields).toHaveBeenCalled();
	expect(isDirty).toHaveBeenCalled();
	expect(controller.getSnapshot()).toEqual({});
	controller.dispose();
});

it('does not read the presentation in the scope that tells of its load', async () => {
	const { controller, fields } = setup({ start: vi.fn() });
	controller.loading();
	controller.loaded();
	expect(fields).not.toHaveBeenCalled();
	await Promise.resolve();
	expect(fields).toHaveBeenCalled();
	controller.dispose();
});

it('reads nothing of a presentation whose storage has no live changes', () => {
	const { controller, fields } = setup(undefined);
	controller.sync();
	expect(controller.isLive()).toBe(false);
	expect(fields).not.toHaveBeenCalled();
});
