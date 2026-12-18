// @vitest-environment jsdom
// Word's Share dialog shares through the `collaboration` property, as a host's prop does: a host's
// own controls must still see the dialog's room as the editor's, and be able to leave it.
import { afterEach, expect, it, vi } from 'vitest';
import {
	COLLABORATION_PROP_MESSAGE,
	createEditorCollaboration,
} from '../bindings/collaboration/index';
import type { OfficeUiShareDialog } from '../dialog/share-dialog';
import './index';

afterEach(() => document.body.replaceChildren());

it('a room started in the Share dialog belongs to the editor, and leave() ends it', async () => {
	const editor = document.createElement('docx-editor');
	document.body.append(editor);
	const sharing = createEditorCollaboration();
	sharing.follow(editor);
	const dialog = editor.shadowRoot!.querySelector<OfficeUiShareDialog>('office-ui-share-dialog')!;
	const options = { roomId: 'word-dialog-room', user: { name: 'Ada' }, intent: 'create' as const };
	dialog.dispatchEvent(new CustomEvent('office-share-start', { detail: { options } }));
	await vi.waitFor(() => expect(sharing.getSnapshot().active).toBe(true));
	expect(sharing.getSnapshot()).toMatchObject({ owner: 'editor', roomId: options.roomId });
	await expect(sharing.join({ roomId: 'other' })).rejects.toThrow('Leave the current');
	expect(sharing.leave()).toBe(true);
	expect(sharing.getSnapshot()).toMatchObject({ active: false, owner: 'none' });
	expect(editor.collaboration).toBeNull();

	// The same property set by the host is the prop.
	editor.collaboration = { ...options };
	await vi.waitFor(() => expect(sharing.getSnapshot()).toMatchObject({ owner: 'prop' }));
	await expect(sharing.join({ roomId: 'other' })).rejects.toThrow(COLLABORATION_PROP_MESSAGE);
	expect(sharing.leave()).toBe(false);
	sharing.release();
	editor.stopCollaboration();
});
