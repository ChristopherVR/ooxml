// @vitest-environment jsdom
// A text box edited in place on a Print Layout page, where closing another story draws the pages
// again. Draft and the pictures in a box: `picture-look.test.ts`.
import { describe, expect, it, vi } from 'vitest';
import { everyStory, openPackage, setUpEditors } from './__fixtures__/picture-stories';

setUpEditors();
type Opened = Awaited<ReturnType<typeof openPackage>>;

const dblclick = (element: Element, clientY = 0) =>
	element.dispatchEvent(
		new MouseEvent('dblclick', { bubbles: true, cancelable: true, composed: true, clientY }),
	);

async function inPrintLayout() {
	const opened = await openPackage(await everyStory());
	opened.core.pages.setViewMode('print');
	const pages = await vi.waitFor(() => {
		const found = opened.root.querySelector<HTMLElement>('.dve-canvas .dve-print-pages');
		if (!found?.querySelector('.dve-print-page')) throw new Error('Nothing is laid out.');
		return found;
	});
	/** The text box as it is drawn now: the picture of the third body paragraph. */
	const box = () => {
		const { view } = opened;
		const $pos = view.state.doc.resolve(opened.picturePositions()[1]!);
		const line = `.dve-print-line[data-block-id="${CSS.escape(String($pos.parent.attrs.id))}"]`;
		const found = pages.querySelector<HTMLElement>(`${line} .dve-print-picture`);
		if (!found) throw new Error('The text box is not drawn.');
		return found;
	};
	return { opened, pages, box };
}

/** Types in the story that is open, at its caret. */
function type(opened: Opened, text: string) {
	const story = opened.core.parts.activeView()!;
	expect(story).toBeDefined();
	story.dispatch(story.state.tr.insertText(text));
	return story;
}

async function expectOpenOver({ opened, pages, box }: Awaited<ReturnType<typeof inPrintLayout>>) {
	await vi.waitFor(() => expect(pages.querySelector('.dve-text-box-editor')).not.toBeNull());
	expect(pages.querySelectorAll('.dve-text-box-editor')).toHaveLength(1);
	expect(box().querySelector('.dve-text-box-editor')).not.toBeNull();
	const inner = opened.core.parts.activeView()!;
	expect(pages.contains(inner.dom)).toBe(true);
	return inner;
}

/** Closing the box lets the pages follow the document again. */
async function expectPagesFollow({ opened, pages }: Awaited<ReturnType<typeof inPrintLayout>>) {
	opened.core.parts.closeOpenStory();
	expect(pages.querySelector('.dve-text-box-editor')).toBeNull();
	const { view } = opened;
	view.dispatch(view.state.tr.insertText('Later', view.state.doc.content.size - 1));
	await vi.waitFor(() => expect(pages.textContent).toContain('Later'));
	expect(opened.errors).toEqual([]);
}

describe('a text box on a Print Layout page', () => {
	it('opens where it is drawn after the open header was closed and the pages redrawn', async () => {
		const print = await inPrintLayout();
		const { opened, pages, box } = print;
		opened.select(1);
		dblclick(pages.querySelector('.dve-print-header')!, 1);
		const header = type(opened, 'Typed');
		const before = box();
		dblclick(before);
		await expectOpenOver(print);
		expect(before.isConnected).toBe(false);
		expect(header.isDestroyed).toBe(true);
		expect(pages.querySelector('.dve-print-header')!.textContent).toContain('Typed');
		await expectPagesFollow(print);
	});

	it('opens where it is drawn after an open note was closed', async () => {
		const print = await inPrintLayout();
		const { opened, pages, box } = print;
		// The footnote mark follows the five letters of “Notes”.
		dblclick(pages.querySelector('.dve-print-line span[data-source-start="5"]')!);
		const note = type(opened, 'Typed');
		opened.select(1);
		dblclick(box());
		await expectOpenOver(print);
		expect(note.isDestroyed).toBe(true);
		await expectPagesFollow(print);
	});

	it('stays open when it is double-clicked again while its editor loads', async () => {
		const print = await inPrintLayout();
		const { opened, box } = print;
		opened.select(1);
		dblclick(box());
		dblclick(box());
		const inner = await expectOpenOver(print);
		// Both loads have been answered by now.
		await new Promise((resolve) => setTimeout(resolve, 20));
		expect(inner.isDestroyed).toBe(false);
		expect(await expectOpenOver(print)).toBe(inner);
		await expectPagesFollow(print);
	});
});
