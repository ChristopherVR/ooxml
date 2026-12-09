// @vitest-environment jsdom
import { EditorState } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { afterEach, describe, expect, it } from 'vitest';
import { createFontDialog } from './font-dialog';
import { FONT_FAMILIES } from './ribbon-combo';
import { schema } from './schema';

afterEach(() => document.body.replaceChildren());

function view() {
	const doc = schema.node('doc', null, [
		schema.nodes.paragraph!.create({ id: 'p' }, schema.text('text')),
	]);
	return new EditorView(document.createElement('div'), {
		state: EditorState.create({ doc, schema }),
	});
}

const offered = (dialog: HTMLElement) =>
	[...dialog.querySelectorAll('datalist option')].map((option) => option.textContent);

describe('Font dialog font list', () => {
	it("offers the host's font names, read each time the dialog opens", () => {
		const editor = view();
		let families: readonly string[] | undefined = ['Marianne', 'Luciole', 'Marianne'];
		const dialog = createFontDialog(
			() => editor,
			() => editor,
			() => families,
		);
		document.body.append(dialog.element);
		dialog.open();
		expect(offered(dialog.element)).toEqual(['Marianne', 'Luciole']);
		dialog.close();
		families = undefined;
		dialog.open();
		expect(offered(dialog.element)).toEqual([...FONT_FAMILIES]);
	});
});
