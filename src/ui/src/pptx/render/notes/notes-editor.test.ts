import { expect, it } from 'vitest';

import { notesFieldPlaceholderKey } from './notes-editor';

it('invites typing in an empty notes field only where the notes can be changed', () => {
	expect(notesFieldPlaceholderKey(false, true)).toBe('pptx.notes.noSlide');
	expect(notesFieldPlaceholderKey(true, true)).toBe('pptx.notes.addSpeakerNotes');
	expect(notesFieldPlaceholderKey(true, false)).toBe('pptx.notes.noNotes');
});
