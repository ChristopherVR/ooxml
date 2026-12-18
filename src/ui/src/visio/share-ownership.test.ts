// @vitest-environment jsdom
// Who owns a room that was started in Visio itself, by the Share dialog.
import { afterEach, expect, it, vi } from 'vitest';
import { createEditorCollaboration } from '../bindings/collaboration/index';
import type { OfficeUiShareDialog } from '../dialog/share-dialog';
import { registerVisioViewer } from './index';

afterEach(() => document.body.replaceChildren());

it('a room started in the Share dialog belongs to the viewer, and leave() ends it', async () => {
	registerVisioViewer();
	const viewer = document.createElement('visio-viewer');
	document.body.append(viewer);
	const sharing = createEditorCollaboration();
	sharing.follow(viewer);
	const roomId = 'visio-dialog-room';
	viewer
		.shadowRoot!.querySelector<OfficeUiShareDialog>('office-ui-share-dialog')!
		.dispatchEvent(new CustomEvent('office-share-start', { detail: { options: { roomId } } }));
	await vi.waitFor(() => expect(sharing.getSnapshot().active).toBe(true), 20_000);
	expect(sharing.getSnapshot()).toMatchObject({ owner: 'editor', roomId });
	await expect(sharing.join({ roomId: 'other' })).rejects.toThrow('Leave the current');
	expect(sharing.leave()).toBe(true);
	expect(sharing.getSnapshot()).toMatchObject({ active: false, owner: 'none' });
	sharing.release();
	viewer.destroy();
});
