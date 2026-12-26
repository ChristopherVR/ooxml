// @vitest-environment jsdom
// Crop and Wrap Text for a picture in a header, footer, footnote or endnote.
import { describe, expect, it } from 'vitest';
import { everyStory, openPackage, openStory, setUpEditors } from './__fixtures__/picture-stories';
import { runArrange } from './arrange-controller';
import { computeMenuItems, menuStateFromView } from './context-menu-items';
import { endCropMode, isCropping, startCropMode } from './picture-crop-mode';
import { pictureOf, setPictureWrap } from './picture-format-commands';

setUpEditors();
const PARTS = {
	header: 'word/header1.xml',
	footer: 'word/footer1.xml',
	footnote: 'word/footnotes.xml',
	endnote: 'word/endnotes.xml',
} as const;
const stories = ['header', 'footer', 'footnote', 'endnote'] as const;
const REASON = 'Drawings in footnotes and endnotes stay in line with the text.';

async function selected(story: (typeof stories)[number]) {
	const opened = await openPackage(await everyStory());
	const view = openStory(opened, story);
	const pos = opened.picturePositions(view)[0]!;
	opened.select(0, view);
	const xml = async () => {
		opened.core.parts.closeOpenStory(false);
		return (await opened.save()).zip.file(PARTS[story])!.async('string');
	};
	const wrapItems = () =>
		computeMenuItems(menuStateFromView(view, false)).filter((item) =>
			item.id.startsWith('picture-wrap-'),
		);
	return { ...opened, view, pos, xml, wrapItems };
}

describe('a picture of another story', () => {
	it.each(stories)('shows Picture Format when it is selected in the %s', async (story) => {
		const { root } = await selected(story);
		const tab = root.querySelector<HTMLElement>('[data-ribbon-tab="picture-format"]')!;
		expect(tab.hasAttribute('data-tab-hidden')).toBe(false);
	});

	it.each(stories)('is cropped with the handles in the %s', async (story) => {
		const { view, pos, xml } = await selected(story);
		expect(startCropMode(view, pos)).toBe(true);
		const width = Number(view.state.doc.nodeAt(pos)!.attrs.widthPx);
		const point = (clientX: number) => ({ bubbles: true, button: 0, clientX, clientY: 0 });
		const find = (selector: string) =>
			document.querySelector(selector) ??
			(view.dom.getRootNode() as ParentNode).querySelector(selector);
		find('.dve-crop-r')!.dispatchEvent(new PointerEvent('pointerdown', point(width)));
		document.dispatchEvent(new PointerEvent('pointermove', point(width * 0.75)));
		document.dispatchEvent(new PointerEvent('pointerup', point(width * 0.75)));
		endCropMode();
		expect(pictureOf(view.state.doc.nodeAt(pos)!).pictureFill?.crop?.cropRight).toBeCloseTo(0.25);
		expect(await xml()).toContain('<a:srcRect r="25000"/>');
	});

	it('ends the crop when its story closes', async () => {
		const { core, view, pos } = await selected('header');
		startCropMode(view, pos);
		core.parts.closeOpenStory(false);
		await Promise.resolve();
		expect(isCropping()).toBe(false);
	});

	it.each(['header', 'footer'] as const)('is wrapped in the %s', async (story) => {
		const { view, xml, wrapItems } = await selected(story);
		expect(wrapItems().every((item) => !item.disabled)).toBe(true);
		expect(setPictureWrap(view, 'square')).toBe(true);
		expect(await xml()).toMatch(/<wp:anchor[\s\S]*<wp:wrapSquare/);
	});

	it.each(['footnote', 'endnote'] as const)('stays in line in the %s', async (story) => {
		const { core, view, xml, wrapItems, root } = await selected(story);
		const [inline, ...floating] = wrapItems();
		expect(inline!.disabled).toBe(false);
		expect(floating.map(({ disabled, reason }) => [disabled, reason])).toEqual(
			floating.map(() => [true, REASON]),
		);
		for (const key of ['wrap', 'position']) {
			const select = root.querySelector<HTMLSelectElement>(
				`[data-ribbon-tab="picture-format"] select[data-arrange="${key}"]`,
			)!;
			const value = key === 'wrap' ? 'square' : 'top-left';
			const option = [...select.options].find((item) => item.value === value)!;
			expect([option.disabled, option.title]).toEqual([true, REASON]);
			runArrange(core, view, { key, value });
		}
		expect(setPictureWrap(view, 'square')).toBe(false);
		expect(await xml()).not.toContain('<wp:anchor');
	});
});

it('closes the open story when the main text takes the focus', async () => {
	const opened = await selected('header');
	expect(opened.core.parts.activeView()).toBeDefined();
	const story = opened.view.dom;
	// The ribbon keeps the story open; the main text does not.
	const root = story.getRootNode();
	const other = document.createElement('div');
	other.className = 'ProseMirror';
	(root instanceof ShadowRoot ? root : document.body).append(other);
	other.dispatchEvent(new FocusEvent('focusin', { bubbles: true, composed: true }));
	expect(opened.core.parts.activeView()).toBeUndefined();
	other.remove();
});
