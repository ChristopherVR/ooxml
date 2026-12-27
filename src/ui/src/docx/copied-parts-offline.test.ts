// @vitest-environment jsdom
// The code that brings notes and the like into a document is downloaded: without a network a paste
// has the text, and says what is missing.
import { TextSelection } from 'prosemirror-state';
import { expect, it, vi } from 'vitest';
import { copyText, placeOf, sourcePackage, targetPackage } from './__fixtures__/copied-text';
import { openPackage, setUpEditors } from './__fixtures__/picture-stories';

vi.mock('./pasted-parts', () => {
	throw new Error('offline');
});
setUpEditors();

it('pastes the text, tells what is missing, and keeps the notes of the document', async () => {
	const from = await openPackage(await sourcePackage());
	const to = await openPackage(await targetPackage());
	const html = copyText(from.view, 'First', ' second');
	const { view } = to;
	const at = placeOf(view, 'Target end') + 'Target end'.length;
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, at)));
	const clipboardData = {
		getData: (format: string) => (format === 'text/html' ? html : ''),
		files: [],
	};
	const event = new Event('paste', { bubbles: true, cancelable: true });
	view.dom.dispatchEvent(Object.assign(event, { clipboardData }));
	await expect.poll(() => view.state.doc.textContent).toContain('Target endFirst1 second');
	expect(to.errors).toEqual([
		'Notes, comments and pictures could not be pasted: check your network connection, then paste again.',
	]);
	const { model } = await to.save();
	expect(model.footnotes).toHaveLength(2);
});
