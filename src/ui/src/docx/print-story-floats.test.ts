// @vitest-environment jsdom
// A floating picture of a header that is open on its page: drag, handles, arrow keys and Undo.
import { NodeSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { everyStory, openPackage, openStory, setUpEditors } from './__fixtures__/picture-stories';
import { runArrange } from './arrange-controller';
import { setPictureWrap } from './picture-format-commands';
import { STORY_FLOAT_TOOLS } from './print-float-selection';
import { attachPrintStoryFloats } from './print-story-floats';

setUpEditors();
afterEach(() => vi.restoreAllMocks());

const PAGE = new DOMRect(100, 50, 800, 1000);
const PARAGRAPH = new DOMRect(200, 100, 600, 40);

/** The header open on a page of 800 by 1000 pixels, its picture floating and selected. */
async function floatingInHeader() {
	const opened = await openPackage(await everyStory());
	const view = openStory(opened, 'header');
	const story = view.dom.parentElement!.parentElement!;
	const sheet = document.createElement('div');
	sheet.className = 'dve-print-page';
	Object.assign(sheet.dataset, {
		pageIndex: '0',
		marginTop: '96',
		marginRight: '100',
		marginBottom: '96',
		marginLeft: '100',
	});
	story.replaceWith(sheet);
	sheet.append(story);
	Object.defineProperties(sheet, {
		offsetWidth: { value: PAGE.width },
		offsetHeight: { value: PAGE.height },
	});
	const placement = () => {
		const { widthPx, heightPx, placement: json } = view.state.doc.nodeAt(1)!.attrs;
		return { widthPx, heightPx, ...JSON.parse(String(json)) };
	};
	vi.spyOn(Element.prototype, 'getBoundingClientRect').mockImplementation(function (this: Element) {
		if (this === sheet) return PAGE;
		if (view.isDestroyed || this !== view.nodeDOM(1)) return PARAGRAPH;
		const { widthPx, heightPx, offsetXPx = 0, offsetYPx = 0 } = placement();
		return new DOMRect(PARAGRAPH.x + offsetXPx, PARAGRAPH.y + offsetYPx, widthPx, heightPx);
	});
	opened.select(0, view);
	expect(setPictureWrap(view, 'square')).toBe(true);
	const detach = attachPrintStoryFloats(story, view, STORY_FLOAT_TOOLS);
	const save = async () => {
		opened.core.parts.closeOpenStory(false);
		return (await opened.save()).zip;
	};
	return { ...opened, view, sheet, story, placement, detach, save };
}

function drag(target: Element, dx: number, dy: number) {
	const point = (x: number, y: number) => ({
		bubbles: true,
		cancelable: true,
		button: 0,
		clientX: 300 + x,
		clientY: 200 + y,
	});
	target.dispatchEvent(new PointerEvent('pointerdown', point(0, 0)));
	window.dispatchEvent(new PointerEvent('pointermove', point(dx, dy)));
	window.dispatchEvent(new PointerEvent('pointerup', point(dx, dy)));
}
const key = (view: EditorView, name: string, init: KeyboardEventInit = {}) =>
	view.dom.dispatchEvent(
		new KeyboardEvent('keydown', { key: name, bubbles: true, cancelable: true, ...init }),
	);
const isSelected = ({ state: { selection } }: EditorView) =>
	selection instanceof NodeSelection && selection.from === 1;

describe('a floating picture of an open header', () => {
	it('is moved by a drag, sized by a handle and saved', async () => {
		const { view, sheet, placement, save } = await floatingInHeader();
		const start = placement();
		drag(view.nodeDOM(1) as Element, 30, 20);
		expect(placement()).toMatchObject({ offsetXPx: 30, offsetYPx: 20, wrap: 'square' });
		expect(isSelected(view)).toBe(true);
		const handles = [...sheet.querySelectorAll('[data-float-handle]')];
		expect(handles).toHaveLength(8);
		drag(sheet.querySelector('[data-float-handle="e"]')!, 24, 0);
		expect(placement()).toMatchObject({ widthPx: start.widthPx + 24, heightPx: start.heightPx });
		const xml = await (await save()).file('word/header1.xml')!.async('string');
		expect(xml).toContain('<wp:posOffset>285750</wp:posOffset>');
		expect(xml).toContain('<wp:posOffset>190500</wp:posOffset>');
		expect(xml).toContain('<wp:extent cx="1143000" cy="457200"/>');
	});

	it('is nudged with the arrow keys, each time one step of Undo', async () => {
		const { core, view, placement } = await floatingInHeader();
		key(view, 'ArrowRight');
		key(view, 'ArrowDown', { ctrlKey: true });
		expect(placement()).toMatchObject({ offsetXPx: 6, offsetYPx: 1 });
		core.parts.runHistory('undo');
		// The story stays open on its page, with the picture still selected.
		expect(core.parts.activeView()).toBe(view);
		expect(placement()).toMatchObject({ offsetXPx: 6, offsetYPx: 0 });
		expect(isSelected(view)).toBe(true);
		core.parts.runHistory('redo');
		expect(placement()).toMatchObject({ offsetXPx: 6, offsetYPx: 1 });
	});

	it('is fixed on the page where it is, and moves with the text again', async () => {
		const { core, view, placement } = await floatingInHeader();
		vi.spyOn(core.pages, 'viewMode', 'get').mockReturnValue('print');
		drag(view.nodeDOM(1) as Element, 30, 20);
		runArrange(core, view, { key: 'wrap', value: 'fix' });
		// The paragraph is 50 pixels below the top of the page.
		expect(placement()).toMatchObject({ relativeFromV: 'page', offsetYPx: 70 });
		vi.mocked(Element.prototype.getBoundingClientRect).mockImplementation(function (this: Element) {
			if (!view.isDestroyed && this === view.nodeDOM(1)) return new DOMRect(230, 120, 96, 48);
			return this.classList.contains('dve-print-page') ? PAGE : PARAGRAPH;
		});
		runArrange(core, view, { key: 'wrap', value: 'move' });
		expect(placement()).toMatchObject({ relativeFromV: 'paragraph', offsetYPx: 20 });
	});

	it('leaves the keys and the page alone once its story closed', async () => {
		const { view, sheet, placement, detach } = await floatingInHeader();
		detach();
		expect(sheet.querySelector('.dve-print-float-frame')).toBeNull();
		key(view, 'ArrowRight');
		expect(placement().offsetXPx ?? 0).toBe(0);
	});
});

it('puts a floating picture in line that is pasted into a note', async () => {
	const opened = await openPackage(await everyStory());
	const header = openStory(opened, 'header');
	opened.select(0, header);
	setPictureWrap(header, 'square');
	const floating = header.state.doc.nodeAt(1)!.toJSON();
	expect(floating.attrs.anchored).toBe(true);
	const note = openStory(opened, 'footnote');
	const at = note.state.doc.child(0).nodeSize - 1;
	note.dispatch(note.state.tr.insert(at, note.state.schema.nodeFromJSON(floating)));
	expect(note.state.doc.nodeAt(at)!.attrs).toMatchObject({ anchored: false, placement: null });
	opened.core.parts.closeOpenStory(false);
	const xml = await (await opened.save()).zip.file('word/footnotes.xml')!.async('string');
	expect(xml.match(/<wp:inline/g)).toHaveLength(2);
	expect(xml).not.toContain('<wp:anchor');
});
