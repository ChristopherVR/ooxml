/** When the live changes of the open presentation run, whatever the viewer is made with. */
import { expect, it, vi } from 'vitest';

import { createLiveDocumentController, type LiveDocumentHost } from './live-document-controller';

function setup(
	live: object | undefined,
	{ isNew = false, isPicked = false, isRecovery = false, isProtected = false } = {},
) {
	const fields = vi.fn(() => ({ slides: [], templates: {} }));
	const isDirty = vi.fn(() => false);
	const host = {
		handler: () => ({ isRecoveryCopy: () => isRecovery }),
		fields,
		sources: () => [],
		root: () => null,
		serialize: async () => new Uint8Array([1]),
		translate: (key: string) => key,
		isDirty,
		view: () => ({
			storage: { save: vi.fn(), live },
			fileName: 'Deck.pptx',
			isNew,
			isLoaded: true,
			isShared: false,
			isProtected,
			canEdit: true,
			isEnabled: true,
		}),
		documents: { isPicked: () => isPicked },
	} as unknown as LiveDocumentHost;
	return { controller: createLiveDocumentController(host), host, fields, isDirty };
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

it('tells when another presentation takes the place of the open one, but not in a room', async () => {
	const { controller, host } = setup({ start: vi.fn() });
	const isOver = vi.fn();
	const forget = controller.onReplaced(isOver);
	controller.loading();
	expect(isOver).not.toHaveBeenCalled();
	await Promise.resolve();
	expect(isOver).toHaveBeenCalledOnce();
	const view = host.view();
	vi.spyOn(host, 'view').mockReturnValue({ ...view, isShared: true });
	controller.loading();
	await Promise.resolve();
	expect(isOver).toHaveBeenCalledOnce();
	vi.mocked(host.view).mockReturnValue(view);
	forget();
	controller.loading();
	await Promise.resolve();
	expect(isOver).toHaveBeenCalledOnce();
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

it.each([
	[{}, true],
	[{ isNew: true }, false],
	[{ isPicked: true }, false],
	[{ isRecovery: true }, false],
])('follows the storage only for the presentation it holds: %o', (open, isLive) => {
	const { controller, fields } = setup({ start: vi.fn() }, open);
	controller.sync();
	expect(controller.isLive()).toBe(isLive);
	// A reactive scope still has to see the edits made after the save that puts it there.
	expect(fields).toHaveBeenCalled();
	controller.dispose();
});

it('reads nothing of a presentation whose storage has no live changes', () => {
	const { controller, fields } = setup(undefined);
	controller.sync();
	expect(controller.isLive()).toBe(false);
	expect(fields).not.toHaveBeenCalled();
});

it('gives the audience window what is open, but not a copy that asks the room for a password', async () => {
	const deck = async (open: object) => {
		const { controller } = setup(undefined, open);
		return controller.sessionDecks(() => undefined).getCurrentDeck();
	};
	expect(await deck({})).toEqual(new Uint8Array([1]));
	expect(await deck({ isProtected: true })).toBeNull();
});

it('writes the deck for the audience window again when a change came into its write', async () => {
	const { controller, host } = setup(undefined);
	const serialize = vi.fn(host.serialize).mockRejectedValueOnce(new Error('It changed'));
	host.serialize = serialize;
	expect(await controller.sessionDecks(() => undefined).getCurrentDeck()).toEqual(
		new Uint8Array([1]),
	);
	expect(serialize).toHaveBeenCalledTimes(2);
});

it('leaves an audience window to its presenter', () => {
	vi.stubGlobal('location', { hash: '#pptx-audience&nonce=0f9b6f5e-3a55-4d0a-9c9f-0d6e8a4c1b2f' });
	try {
		const { controller } = setup({ start: vi.fn() });
		controller.sync();
		expect(controller.isLive()).toBe(false);
	} finally {
		vi.unstubAllGlobals();
	}
});
