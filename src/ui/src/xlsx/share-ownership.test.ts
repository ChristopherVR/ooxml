// @vitest-environment jsdom
// Who owns a room that was started in Excel itself, by the Share dialog or `startCollaboration`.
import { afterEach, beforeAll, expect, it, vi } from 'vitest';
import { createEditorCollaboration } from '../bindings/collaboration/index';
import type { OfficeUiShareDialog } from '../dialog/share-dialog';
import { defineXlsxEditor, type XlsxEditorElement } from './index';

beforeAll(() => defineXlsxEditor());
afterEach(() => document.body.replaceChildren());

const STARTS: Record<string, (editor: XlsxEditorElement, roomId: string) => void> = {
	'the Share dialog': (editor, roomId) =>
		void editor
			.shadowRoot!.querySelector<OfficeUiShareDialog>('office-ui-share-dialog')!
			.dispatchEvent(new CustomEvent('office-share-start', { detail: { options: { roomId } } })),
	startCollaboration: (editor, roomId) => void editor.startCollaboration({ roomId }),
};

it.each(Object.entries(STARTS))(
	'a room started by %s belongs to the editor, and leave() ends it',
	async (name, start) => {
		const editor = document.createElement('xlsx-editor') as XlsxEditorElement;
		document.body.append(editor);
		editor.newWorkbook();
		const sharing = createEditorCollaboration();
		sharing.follow(editor);
		const roomId = `excel-${name.replaceAll(' ', '-')}`;
		start(editor, roomId);
		await vi.waitFor(() => expect(sharing.getSnapshot().active).toBe(true));
		expect(sharing.getSnapshot()).toMatchObject({ owner: 'editor', roomId });
		await expect(sharing.join({ roomId: 'other' })).rejects.toThrow('Leave the current');
		expect(sharing.leave()).toBe(true);
		expect(sharing.getSnapshot()).toMatchObject({ active: false, owner: 'none' });
		sharing.release();
	},
);
