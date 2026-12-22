// @vitest-environment jsdom
// The look drawn into a picture, Reset Picture & Size, pictures in text boxes and Compress Pictures
// on the whole document. The drawing itself needs a browser: `e2e/docx/picture-look.spec.ts`.
import { trackChangesPluginKey } from 'ooxml-core/docx/ui';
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
import { EDITOR_LOCALES } from './localization';
import { keepsOriginal } from './picture-compress';
import {
	applyPictureLook,
	chosenPicture,
	hasForeignLayer,
	naturalPictureSize,
	untouchedImage,
} from './picture-look';
import { selectedTextBox, updateTextBox } from './text-box-commands';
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

	it('leaves a look from Word alone when its original cannot be read', async () => {
		const layer =
			'<a:extLst><a:ext uri="{BEBA8EAE-BF5A-486C-A8C5-ECC9F3942E4B}"><a14:imgProps xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><a14:imgLayer r:embed="rId2"><a14:imgEffect><a14:sharpenSoften amount="50000"/></a14:imgEffect></a14:imgLayer></a14:imgProps></a:ext></a:extLst>';
		const opened = await openPackage(
			await packageOf({
				body: paragraph(pictureRun({ id: 1, blip: layer })),
				bodyRels: imageRel('rId1', 'media/image1.png') + imageRel('rId2', 'media/hdphoto1.wdp'),
				parts: {
					[IMAGE]: noisePng(240, 120),
					'word/media/hdphoto1.wdp': new Uint8Array([0x49, 0x49, 0xbc, 1]),
				},
			}),
		);
		opened.select(0);
		const host = hostOf(opened);
		const chosen = chosenPicture(host)!;
		expect(chosen.image.pictureFill?.layer).toBeUndefined();
		expect(hasForeignLayer(chosen.image)).toBe(true);
		expect(untouchedImage(host, chosen)).toBeUndefined();
		expect(keepsOriginal(chosen.image)).toBe(true);
		await expect(
			applyPictureLook(host, chosen, { settings: { sharpen: 0.5 } }, drawn()),
		).rejects.toThrow();
		expect(opened.core.inserts.pendingMedia.size).toBe(0);
		const { zip } = await opened.save();
		expect(zip.file('word/media/hdphoto1.wdp')).not.toBeNull();
		expect(await zip.file('word/document.xml')!.async('string')).toContain('imgProps');
	});

	it('names every string in every language', () => {
		for (const [key, row] of Object.entries(lookStrings)) {
			expect(row, key).toHaveLength(EDITOR_LOCALES.length);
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

/** The editor of the text box just opened; its module loads with the first one. */
const openedStory = (opened: Opened) =>
	vi.waitFor(() => {
		const view = opened.core.parts.activeView();
		if (!view) throw new Error('No text box is open.');
		return view;
	});

describe('a picture in a text box', () => {
	const openBox = async (opened: Opened) => {
		const { view } = opened;
		// The body, the box and the cell, in that order: the box is the second drawing.
		opened.select(1);
		const dom = view.nodeDOM(view.state.selection.from) as HTMLElement;
		dom.dispatchEvent(new MouseEvent('dblclick', { bubbles: true, composed: true }));
		return { dom, inner: await openedStory(opened) };
	};

	it('is selected in the box’s own editor, where the picture commands act on it', async () => {
		const opened = await openPackage(await everyStory());
		opened.core.pages.setViewMode('draft');
		const { dom, inner } = await openBox(opened);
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

describe('Track Changes and text boxes', () => {
	it('records an edit in a box inside it, without replacing the box', async () => {
		const opened = await openPackage(await everyStory({ settings: '<w:trackRevisions/>' }));
		opened.core.pages.setViewMode('draft');
		const drawings = opened.picturePositions().length;
		opened.select(1);
		const dom = opened.view.nodeDOM(opened.view.state.selection.from) as HTMLElement;
		dom.dispatchEvent(new MouseEvent('dblclick', { bubbles: true, composed: true }));
		const inner = await openedStory(opened);
		inner.dispatch(inner.state.tr.insertText('typed', 1));
		inner.dispatch(inner.state.tr.insertText('more', 1));
		opened.core.parts.closeOpenStory();
		expect(opened.picturePositions()).toHaveLength(drawings);
		expect(opened.editor.documentModel!.blocks).toHaveLength(5);
		const { zip } = await opened.save();
		const xml = await zip.file('word/document.xml')!.async('string');
		expect(xml).not.toContain('<w:del ');
		expect(xml).toContain('<w:ins ');
	});

	it('does not record an adjusted WordArt transform as another box', async () => {
		const opened = await openPackage(await everyStory({ settings: '<w:trackRevisions/>' }));
		const { view } = opened;
		opened.select(1);
		const at = view.state.selection.from;
		const wordArt = { fill: '1769A5', warp: { preset: 'textInflate' } };
		const settings = { lines: ['Art'], widthPx: 192, heightPx: 96, border: false, wordArt };
		// Make the box WordArt outside the recording, then drag its handle.
		const node = view.state.doc.nodeAt(at)!;
		view.dispatch(
			view.state.tr
				.setNodeMarkup(at, undefined, { ...node.attrs, textBoxEditable: true })
				.setMeta(trackChangesPluginKey, { tracked: true }),
		);
		updateTextBox(view, at, settings, true);
		const drawings = opened.picturePositions().length;
		const warp = { preset: 'textInflate', guides: [{ name: 'adj', formula: 'val 9000' }] };
		updateTextBox(view, at, { ...settings, wordArt: { ...wordArt, warp } }, true);
		expect(opened.picturePositions()).toHaveLength(drawings);
		expect(selectedTextBox(view.state)?.settings.wordArt?.warp).toEqual(warp);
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
