// @vitest-environment jsdom
// The look drawn into a picture, Reset Picture & Size, pictures in text boxes and Compress Pictures
// on the whole document. The drawing itself needs a browser: `e2e/docx/picture-look.spec.ts`.
import { undo } from 'prosemirror-history';
import { describe, expect, it, vi } from 'vitest';
import {
	compress,
	everyStory,
	imageRel,
	noisePng,
	openPackage,
	packageOf,
	paragraph,
	pictureRun,
	picturesIn,
	setUpEditors,
	storyParts,
	STORY_MEDIA,
} from './__fixtures__/picture-stories';
import { applyPictureLook, chosenPicture, naturalPictureSize } from './picture-look';
import { lookString, lookStrings } from './picture-look-strings';

setUpEditors();
const CHANGED = /^word\/media\/dve-/;
const IMAGE = 'word/media/image1.png';
type Opened = Awaited<ReturnType<typeof openPackage>>;

const hostOf = ({ core }: Opened) =>
	(
		core.inserts as unknown as {
			pictureLookHost(): Parameters<typeof applyPictureLook>[0];
		}
	).pictureLookHost();
const onePicture = async () => {
	const opened = await openPackage(
		await packageOf({
			body: paragraph(pictureRun({ id: 1 })),
			bodyRels: imageRel('rId1', 'media/image1.png'),
			parts: { [IMAGE]: noisePng(240, 120) },
		}),
	);
	opened.select(0);
	return opened;
};
const drawn = () => ({ image: new Blob([noisePng(240, 120, 9).slice()], { type: 'image/png' }) });
const imageOf = ({ editor }: Opened) => picturesIn(editor.documentModel!.blocks)[0]!;

describe('a look drawn into a picture', () => {
	it('shows the drawn image, keeps the original and comes back from the file', async () => {
		const opened = await onePicture();
		const host = hostOf(opened);
		const settings = { sharpen: 0.25, saturation: 0.33 };
		expect(await applyPictureLook(host, chosenPicture(host)!, { settings }, drawn())).toBe(
			'applied',
		);
		expect(imageOf(opened).partName).toMatch(CHANGED);
		const { model, zip } = await opened.save();
		const saved = picturesIn(model.blocks)[0]!;
		expect(saved.pictureFill?.layer).toMatchObject({ contentType: 'image/png', ...settings });
		const original = saved.pictureFill!.layer!.partName;
		expect(await zip.file(original)!.async('uint8array')).toEqual(noisePng(240, 120));
		expect(await zip.file(saved.partName)!.async('uint8array')).toEqual(noisePng(240, 120, 9));
	});

	it('is one undo step, and Reset Picture takes it away', async () => {
		const opened = await onePicture();
		const host = hostOf(opened);
		await applyPictureLook(host, chosenPicture(host)!, { settings: { sharpen: 0.5 } }, drawn());
		undo(opened.view.state, opened.view.dispatch);
		expect(imageOf(opened)).toMatchObject({ partName: IMAGE });
		opened.select(0);
		await applyPictureLook(host, chosenPicture(host)!, { settings: { sharpen: 0.5 } }, drawn());
		await applyPictureLook(host, chosenPicture(host)!, { edits: [{ key: 'reset' }] });
		expect(imageOf(opened).partName).toBe(IMAGE);
		expect(imageOf(opened).pictureFill?.layer).toBeUndefined();
	});

	it('is dropped, with nothing staged, when the picture changed meanwhile', async () => {
		const opened = await onePicture();
		const host = hostOf(opened);
		const chosen = chosenPicture(host)!;
		opened.view.dispatch(opened.view.state.tr.delete(chosen.pos, chosen.pos + 1));
		expect(await applyPictureLook(host, chosen, { settings: { sharpen: 0.5 } }, drawn())).toBe(
			'changed',
		);
		expect(opened.core.inserts.pendingMedia.size).toBe(0);
	});

	it('names every string in every language', () => {
		for (const [key, row] of Object.entries(lookStrings)) {
			expect(row, key).toHaveLength(5);
			expect(row.every(Boolean), key).toBe(true);
		}
		expect(lookString('de', 'softEdgePoints', { size: 5 })).toContain('5');
	});
});

it('measures a picture at 96 pixels per inch when its file names no resolution', async () => {
	expect(await naturalPictureSize(noisePng(240, 120), 'image/png')).toEqual({
		widthPx: 240,
		heightPx: 120,
	});
	const large = await naturalPictureSize(noisePng(4224, 32), 'image/png');
	expect(large).toEqual({ widthPx: 2112, heightPx: 16 });
});

describe('a picture in a text box', () => {
	const openBox = (opened: Opened) => {
		const { view } = opened;
		// The body, the box and the cell, in that order: the box is the second drawing.
		opened.select(1);
		const dom = view.nodeDOM(view.state.selection.from) as HTMLElement;
		dom.dispatchEvent(new MouseEvent('dblclick', { bubbles: true, composed: true }));
		return { dom, inner: opened.core.parts.activeView() };
	};

	it('is selected in the box’s own editor, where the picture commands act on it', async () => {
		const opened = await openPackage(await everyStory());
		opened.core.pages.setViewMode('draft');
		const { dom, inner } = openBox(opened);
		expect(inner).toBeDefined();
		expect(dom.querySelector('.dve-text-box-editor')).not.toBeNull();
		opened.select(0, inner);
		await opened.change(noisePng(240, 120, 9));
		opened.core.parts.closeOpenStory();
		expect(dom.querySelector('.dve-text-box-editor')).toBeNull();
		expect(opened.errors).toEqual([]);
		const { model } = await opened.save();
		expect(storyParts(model).body).toEqual([
			STORY_MEDIA.body,
			expect.stringMatching(CHANGED),
			STORY_MEDIA.cell,
		]);
	});
});

it('Compress Pictures without “only this picture” covers every story in one undo step', async () => {
	const opened = await openPackage(await everyStory());
	opened.select(0);
	const dialog = await compress(opened, { only: false });
	expect(dialog.textContent).toContain('Pictures compressed: 7. Skipped: 0.');
	const changed = expect.stringMatching(CHANGED);
	const all = {
		body: [changed, changed, changed],
		header: [changed],
		footer: [changed],
		footnote: [changed],
		endnote: [changed],
	};
	expect(storyParts(opened.editor.documentModel!)).toEqual(all);
	expect(storyParts((await opened.save()).model)).toEqual(all);
	undo(opened.view.state, opened.view.dispatch);
	await vi.waitFor(() =>
		expect(storyParts(opened.editor.documentModel!).header).toEqual([STORY_MEDIA.header]),
	);
	expect(storyParts(opened.editor.documentModel!).body).toEqual([
		STORY_MEDIA.body,
		STORY_MEDIA.box,
		STORY_MEDIA.cell,
	]);
});
