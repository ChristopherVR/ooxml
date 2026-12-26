import { resolveCustomization } from 'ooxml-ui/pptx';
import { expect, it, vi } from 'vitest';

import { attachShowCaptions } from './show-captions';
import { createStore } from './state';
import { createInitialViewerState } from './state/viewer-state';

function harness() {
	let active = false;
	const captions = {
		isActive: () => active,
		toggle: vi.fn(() => (active = !active)),
		dispose: vi.fn(() => {
			active = false;
		}),
	};
	const store = createStore(createInitialViewerState());
	const host = { resolved: resolveCustomization(undefined), hasRoom: true };
	const attached = attachShowCaptions({
		store,
		captions,
		getCustomization: () => host.resolved,
		hasRoom: () => host.hasRoom,
	});
	return { attached, captions, host, store };
}

it('listens only while a show runs with captions on', () => {
	const { captions, store } = harness();
	store.set({ presentationProperties: { showSubtitles: true } });
	expect(captions.isActive()).toBeFalsy();
	store.set({ presenting: true });
	expect(captions.isActive()).toBeTruthy();
	store.set({ presentationProperties: {} });
	expect(captions.isActive()).toBeFalsy();
	store.set({ presentationProperties: { showSubtitles: true } });
	store.set({ presenting: false });
	expect(captions.isActive()).toBeFalsy();
});

it('stops when the host turns captions off, or the show has no room for them', () => {
	const { attached, captions, host, store } = harness();
	store.set({ presenting: true, presentationProperties: { showSubtitles: true } });
	host.hasRoom = false;
	attached.sync();
	expect(captions.isActive()).toBeFalsy();
	host.hasRoom = true;
	attached.sync();
	expect(captions.isActive()).toBeTruthy();
	host.resolved = resolveCustomization({ captions: { enabled: false } });
	attached.sync();
	expect(captions.isActive()).toBeFalsy();
});

it('releases the microphone with the viewer', () => {
	const { attached, captions, store } = harness();
	store.set({ presenting: true, presentationProperties: { showSubtitles: true } });
	attached.detach();
	expect(captions.dispose).toHaveBeenCalledOnce();
	store.set({ presentationProperties: {} });
	expect(captions.toggle).toHaveBeenCalledOnce();
});
