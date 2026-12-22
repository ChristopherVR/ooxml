// @vitest-environment jsdom
import { EditorState, NodeSelection } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { afterEach, expect, it } from 'vitest';
import { runArrange } from './arrange-controller';
import { describedDrawing } from './arrange-selection';
import type { EditorCore } from './editor-core';
import { schema } from './schema';

const views: EditorView[] = [];
afterEach(() => {
	for (const view of views.splice(0)) view.destroy();
	document.body.replaceChildren();
});

function open(attrs: Record<string, unknown>) {
	const element = document.body.appendChild(document.createElement('div'));
	const root = element.attachShadow({ mode: 'open' });
	const doc = schema.node('doc', null, [
		schema.node('paragraph', { id: 'a' }, [schema.node('image', attrs)]),
	]);
	const view = new EditorView(root.appendChild(document.createElement('div')), {
		state: EditorState.create({ doc, selection: NodeSelection.create(doc, 1) }),
		handleScrollToSelection: () => true,
	});
	views.push(view);
	const core = {
		element,
		locale: 'en',
		readOnly: false,
		pages: { viewMode: 'print' },
		targetView: () => view,
	} as unknown as EditorCore;
	runArrange(core, view, { key: 'alt', value: '' });
	const dialog = root.querySelector<HTMLElement>('.dve-arrange-dialog');
	const ok = () =>
		[...dialog!.querySelectorAll('button')].find((button) => button.textContent === 'OK')!.click();
	return { view, dialog, ok, image: () => view.state.doc.nodeAt(1)!.attrs };
}

it('describes a SmartArt graphic and marks it as decorative', () => {
	const { dialog, ok, image } = open({ unsupported: 'SmartArt', diagram: '{"parts":{}}' });
	const text = dialog!.querySelector('textarea')!;
	const mark = dialog!.querySelector<HTMLInputElement>('input[type="checkbox"]')!;
	expect(mark.checked).toBe(false);
	text.value = 'Four steps in a ring';
	mark.checked = true;
	mark.dispatchEvent(new Event('change'));
	expect(text.disabled).toBe(true);
	ok();
	expect(image()).toMatchObject({ altText: 'Four steps in a ring', decorative: true });
});

it('clears the mark and offers none where the markup has no place for it', () => {
	const marked = open({ partName: 'word/media/a.png', decorative: true });
	const mark = marked.dialog!.querySelector<HTMLInputElement>('input[type="checkbox"]')!;
	expect(mark.checked).toBe(true);
	mark.checked = false;
	mark.dispatchEvent(new Event('change'));
	marked.ok();
	expect(marked.image().decorative).toBeNull();
	const vml = open({ partName: 'word/media/a.png', vmlFloat: true, vmlPicture: true });
	expect(vml.dialog!.querySelector('input[type="checkbox"]')).toBeNull();
});

it('has no description to edit for a watermark or an unread legacy object', () => {
	for (const attrs of [{ watermark: '{}' }, { unsupported: 'Legacy VML drawing' }]) {
		const { view, dialog } = open(attrs);
		expect(dialog).toBeNull();
		expect(describedDrawing(view.state.selection)).toBeUndefined();
	}
});
