// @vitest-environment jsdom
// Saving pictures whose image was changed, copied or moved: each finds the drawing it came from and
// no other, whatever relationship ids the parts of the document share.
import { undo } from 'prosemirror-history';
import type { EditorView } from 'prosemirror-view';
import { NodeSelection, TextSelection } from 'prosemirror-state';
import { describe, expect, it } from 'vitest';
import {
	everyStory,
	externalRel,
	imageRel,
	noisePng,
	openPackage,
	packageOf,
	paragraph,
	pictureRun,
	setUpEditors,
	STORY_MEDIA,
	storyParts,
	textRun,
} from './__fixtures__/picture-stories';
import { acceptAllChanges, rejectAllChanges } from './review-commands';

setUpEditors();
const CHANGED = /^word\/media\/dve-/;
type Opened = Awaited<ReturnType<typeof openPackage>>;
/** Opens the in-place editor of a header, footer or note. */
function openStory({ core }: Opened, story: 'header' | 'footer' | 'footnote' | 'endnote') {
	const container = document.createElement('div');
	document.body.append(container);
	const closed = () => {};
	if (story === 'header' || story === 'footer')
		core.parts.editOnPage({
			container,
			kind: `${story}s`,
			slot: 'default',
			sectionIndex: 0,
			blocks: core.model.sections![0]![`${story}s`]!.default!.blocks,
			closed,
		});
	else core.parts.editNoteOnPage({ container, kind: story, id: '1', closed });
	const view = core.parts.activeView();
	if (!view) throw new Error(`${story} did not open`);
	return view;
}
function copy(view: EditorView): string {
	return view.serializeForClipboard(view.state.selection.content()).dom.innerHTML;
}
function pasteAt(view: EditorView, html: string, at: number) {
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, at)));
	view.pasteHTML(html);
}
const shared = (count: number, docPr = '') =>
	packageOf({
		body: paragraph(
			Array.from({ length: count }, (_, index) => pictureRun({ id: index + 1, docPr })).join(''),
		),
		bodyRels:
			imageRel('rId1', 'media/image1.png') +
			externalRel('rIdL', 'hyperlink', 'https://example.com/'),
		parts: { 'word/media/image1.png': noisePng(40, 20) },
	});

describe('a picture copied from another story', () => {
	const stories = ['header', 'footer', 'footnote', 'endnote'] as const;
	it.each(stories)(
		'from the %s before the body picture with its relationship id',
		async (story) => {
			const opened = await openPackage(await everyStory());
			const view = openStory(opened, story);
			opened.select(0, view);
			const html = copy(view);
			opened.core.parts.closeOpenStory(false);
			pasteAt(opened.view, html, 1);
			const { model, zip } = await opened.save();
			expect(storyParts(model).body.slice(0, 2)).toEqual([STORY_MEDIA[story], STORY_MEDIA.body]);
			const xml = await zip.file('word/document.xml')!.async('string');
			expect(xml).toContain('name="source 1"');
			expect(opened.errors).toEqual([]);
		},
	);

	it.each(stories)('from the body before the picture of the %s', async (story) => {
		const opened = await openPackage(await everyStory());
		opened.select(0);
		const html = copy(opened.view);
		const view = openStory(opened, story);
		pasteAt(view, html, 1);
		opened.core.parts.closeOpenStory(false);
		const { model } = await opened.save();
		expect(storyParts(model)[story]).toEqual([STORY_MEDIA.body, STORY_MEDIA[story]]);
	});

	it('into a table cell, and from one', async () => {
		const opened = await openPackage(await everyStory());
		const { view, picturePositions, select } = opened;
		select(2);
		const cell = copy(view);
		select(0);
		const body = copy(view);
		pasteAt(view, body, picturePositions()[2]!);
		pasteAt(view, cell, 1);
		expect(storyParts((await opened.save()).model).body).toEqual([
			STORY_MEDIA.cell,
			STORY_MEDIA.body,
			STORY_MEDIA.box,
			STORY_MEDIA.body,
			STORY_MEDIA.cell,
		]);
	});
});

describe('Change Picture in every story', () => {
	it.each(['header', 'footer', 'footnote', 'endnote'] as const)(
		'changes the picture of the %s and of no other story',
		async (story) => {
			const opened = await openPackage(await everyStory());
			const view = openStory(opened, story);
			opened.select(0, view);
			await opened.change(noisePng(240, 120, 9));
			opened.core.parts.closeOpenStory(false);
			expect(opened.errors).toEqual([]);
			const { model, zip } = await opened.save();
			const { [story]: changed, ...others } = storyParts(model);
			expect(changed).toEqual([expect.stringMatching(CHANGED)]);
			const { [story]: _old, box, cell, comment: _comment, ...same } = STORY_MEDIA;
			expect(others).toEqual({
				...Object.fromEntries(Object.entries(same).map(([key, part]) => [key, [part]])),
				body: [STORY_MEDIA.body, box, cell],
			});
			// The story's own drawing was kept, and its old image left the package.
			const part = story.endsWith('note') ? `${story}s` : `${story}1`;
			expect(await zip.file(`word/${part}.xml`)!.async('string')).toContain('name="source ');
			expect(zip.file(STORY_MEDIA[story])).toBeNull();
		},
	);

	it('changes a picture in a table cell, and leaves comments and text boxes as they are', async () => {
		const bytes = await everyStory();
		const opened = await openPackage(bytes);
		opened.select(2);
		await opened.change(noisePng(240, 120, 9));
		const { model, zip } = await opened.save();
		expect(storyParts(model).body).toEqual([
			STORY_MEDIA.body,
			STORY_MEDIA.box,
			expect.stringMatching(CHANGED),
		]);
		const before = await openPackage(bytes).then(({ save }) => save());
		for (const part of ['word/comments.xml', STORY_MEDIA.comment, STORY_MEDIA.box])
			expect(await zip.file(part)!.async('uint8array')).toEqual(
				await before.zip.file(part)!.async('uint8array'),
			);
	});
});

describe('a changed picture keeps its own drawing', () => {
	it('when another picture shares its image, through edits, undo and several saves', async () => {
		const opened = await openPackage(await shared(2));
		const { view, select, change, save } = opened;
		select(1);
		await change(noisePng(40, 20, 5));
		const first = await save();
		const second = await save();
		expect(second.bytes).toEqual(first.bytes);
		view.dispatch(view.state.tr.insertText('text ', 1));
		const third = await save();
		for (const { model, zip } of [first, third]) {
			const [kept, changed] = storyParts(model).body;
			expect([kept, changed]).toEqual(['word/media/image1.png', expect.stringMatching(CHANGED)]);
			const xml = await zip.file('word/document.xml')!.async('string');
			expect(xml.indexOf('name="source 1"')).toBeLessThan(xml.indexOf('name="source 2"'));
		}
		undo(view.state, view.dispatch);
		undo(view.state, view.dispatch);
		expect(storyParts((await save()).model).body).toEqual(Array(2).fill('word/media/image1.png'));
	});

	it.each([1, 2])('copied beside itself, of %i that share the image', async (count) => {
		const { view, select, change, save, picturePositions, errors } = await openPackage(
			await shared(count),
		);
		select(0);
		await change(noisePng(40, 20, 5));
		const html = copy(view);
		pasteAt(view, html, 1);
		pasteAt(view, html, picturePositions().at(-1)! + 1);
		const { model, zip } = await save();
		const parts = storyParts(model).body;
		expect(parts).toHaveLength(count + 2);
		expect(parts.filter((part) => part === 'word/media/image1.png')).toHaveLength(count - 1);
		expect(new Set(parts).size).toBe(count);
		const xml = await zip.file('word/document.xml')!.async('string');
		const ids = [...xml.matchAll(/<wp:docPr id="(\d+)"/g)].map((match) => match[1]);
		expect(new Set(ids).size).toBe(count + 2);
		expect(errors).toEqual([]);
	});

	it('cut and pasted back into its paragraph', async () => {
		const { view, select, change, save } = await openPackage(await shared(1));
		select(0);
		await change(noisePng(40, 20, 5));
		const html = copy(view);
		view.dispatch(view.state.tr.deleteSelection());
		pasteAt(view, html, 1);
		const { zip, model } = await save();
		expect(storyParts(model).body).toEqual([expect.stringMatching(CHANGED)]);
		expect(await zip.file('word/document.xml')!.async('string')).toContain('name="source 1"');
	});

	it.each([1, 2])(
		'as a tracked change, its drawing hyperlink too, of %i pictures',
		async (count) => {
			const link =
				'<a:hlinkClick xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" r:id="rIdL"/>';
			for (const decide of [undefined, acceptAllChanges, rejectAllChanges]) {
				const opened = await openPackage(await shared(count, link));
				const { view, select, change, save, errors, core } = opened;
				core.model.trackChanges = true;
				view.dispatch(view.state.tr.setDocAttribute('trackChanges', true));
				select(0);
				await change(noisePng(40, 20, 5));
				expect(errors).toEqual([]);
				decide?.(view);
				const { zip, model } = await save();
				const xml = await zip.file('word/document.xml')!.async('string');
				const total = count + (decide ? 0 : 1);
				expect(xml.match(/hlinkClick[^>]*r:id="rIdL"/g)).toHaveLength(total);
				const ids = [...xml.matchAll(/<wp:docPr id="(\d+)"/g)].map((match) => match[1]);
				expect(new Set(ids).size).toBe(total);
				const parts = storyParts(model).body;
				expect(parts.filter((part) => CHANGED.test(part))).toHaveLength(
					decide === rejectAllChanges ? 0 : 1,
				);
				if (!decide) expect(xml).toMatch(/<w:del [\s\S]*<\/w:del><w:ins /);
			}
		},
	);

	it('when only its twin, the very same picture, was selected while the file was read', async () => {
		const { view, select, change, picturePositions } = await openPackage(await shared(1));
		const node = view.state.doc.nodeAt(picturePositions()[0]!)!;
		view.dispatch(view.state.tr.insert(picturePositions()[0]! + 1, node));
		select(0);
		const pending = change(noisePng(40, 20, 5));
		select(1);
		await pending;
		const parts = picturePositions().map((pos) => view.state.doc.nodeAt(pos)!.attrs.partName);
		expect(parts).toEqual(Array(2).fill('word/media/image1.png'));
		expect((view.state.selection as NodeSelection).from).toBe(picturePositions()[1]);
	});
});

describe('a picture pasted into another document', () => {
	it('brings its image along and never takes the one of the same name', async () => {
		const from = await openPackage(await everyStory());
		from.select(0);
		const image = noisePng(240, 120, 9);
		await from.change(image);
		const changed = copy(from.view);
		const to = await openPackage(await everyStory({ seed: 2 }));
		pasteAt(to.view, changed, 1);
		const { model, zip } = await to.save();
		const [pasted, own] = storyParts(model).body;
		expect(own).toBe(STORY_MEDIA.body);
		expect(await zip.file(String(pasted))!.async('uint8array')).toEqual(image);
	});

	it('also when it was not changed', async () => {
		const from = await openPackage(await everyStory());
		from.select(0);
		const html = copy(from.view);
		const to = await openPackage(await everyStory({ seed: 2 }));
		pasteAt(to.view, html, 1);
		const { model, zip } = await to.save();
		const [pasted, own] = storyParts(model).body;
		expect(own).toBe(STORY_MEDIA.body);
		expect(pasted).not.toBe(own);
		expect(await zip.file(String(pasted))!.async('uint8array')).toEqual(noisePng(240, 120, 100));
		expect(await zip.file(String(own))!.async('uint8array')).toEqual(noisePng(240, 120, 200));
	});

	it('is left out when its image cannot be had, so the document can still be saved', async () => {
		const from = await openPackage(await everyStory());
		from.select(0);
		const html = copy(from.view).replace(/data-rel-id="[^"]*"/, 'data-rel-id="rId1#0-1"');
		const to = await openPackage(await everyStory({ seed: 2 }));
		pasteAt(to.view, `<p>before ${html} after</p>`, 1);
		expect(storyParts((await to.save()).model).body[0]).toBe(STORY_MEDIA.body);
		expect(to.errors).toHaveLength(1);
		expect(to.view.state.doc.textContent).toContain('before');
	});
});

it('keeps a picture after text typed before it', async () => {
	const { view, select, change, save } = await openPackage(
		await packageOf({
			body: paragraph(textRun('One ') + pictureRun({ id: 1 }) + textRun(' two')),
			bodyRels: imageRel('rId1', 'media/image1.png'),
			parts: { 'word/media/image1.png': noisePng(40, 20) },
		}),
	);
	select(0);
	await change(noisePng(40, 20, 5));
	view.dispatch(view.state.tr.insertText('New', 2));
	const { zip } = await save();
	expect(await zip.file('word/document.xml')!.async('string')).toContain('name="source 1"');
});
