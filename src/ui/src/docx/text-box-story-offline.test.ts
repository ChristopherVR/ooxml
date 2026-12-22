// @vitest-environment jsdom
// What a text box and WordArt say when the module behind them cannot be loaded.
import { trackChangesPluginKey } from 'ooxml-core/docx/ui';
import { expect, it, vi } from 'vitest';
import { everyStory, openPackage, setUpEditors } from './__fixtures__/picture-stories';
import { updateTextBox } from './text-box-commands';

vi.mock('./text-box-story-open', () => {
	throw new Error('offline');
});
vi.mock('./word-art-handles-mount', () => {
	throw new Error('offline');
});
setUpEditors();

it('reports a text box editor that cannot be loaded, each time it is asked for', async () => {
	const opened = await openPackage(await everyStory());
	opened.core.pages.setViewMode('draft');
	opened.select(1);
	const { view } = opened;
	const dom = view.nodeDOM(view.state.selection.from) as HTMLElement;
	for (const count of [1, 2]) {
		dom.dispatchEvent(new MouseEvent('dblclick', { bubbles: true, composed: true }));
		await vi.waitFor(() => expect(opened.errors).toHaveLength(count));
	}
	expect(opened.core.parts.activeView()).toBeUndefined();
});

it('reports WordArt handles that cannot be loaded once for each WordArt', async () => {
	const opened = await openPackage(await everyStory());
	opened.core.pages.setViewMode('draft');
	const { view } = opened;
	opened.select(1);
	const at = view.state.selection.from;
	view.dispatch(
		view.state.tr
			.setNodeMarkup(at, undefined, { ...view.state.doc.nodeAt(at)!.attrs, textBoxEditable: true })
			.setMeta(trackChangesPluginKey, { tracked: true }),
	);
	const wordArt = { fill: '1769A5', warp: { preset: 'textInflate' } };
	updateTextBox(
		view,
		at,
		{ lines: ['Art'], widthPx: 192, heightPx: 96, border: false, wordArt },
		true,
	);
	opened.select(1);
	await vi.waitFor(() => expect(opened.errors).toHaveLength(1));
	opened.select(0);
	opened.select(1);
	await new Promise((resolve) => setTimeout(resolve, 20));
	expect(opened.errors).toHaveLength(1);
});
