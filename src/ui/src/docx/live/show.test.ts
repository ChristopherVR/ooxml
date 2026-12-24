// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';
import { undoDepth } from 'prosemirror-history';
import { loadDocument } from 'ooxml-core/docx/load';
import type { Paragraph } from 'ooxml-core/docx';
import {
	cell,
	paragraph,
	run,
	table,
	template,
} from '../../../../core/docx/content-controls/test-fixture';
import { inlinePicture, picturePackage } from '../../../../core/docx/test-support/picture-package';
import { registerDocxEditor } from '../index';
import {
	changedBySomebody,
	coreOf,
	fileOf,
	openEditor,
	paragraphsOf,
	placeOf,
	show,
	textsOf,
	type,
	viewOf,
} from './test-editor';

registerDocxEditor();
afterEach(() => {
	document.body.replaceChildren();
	vi.restoreAllMocks();
});

const inserted = (text: string): Paragraph => ({
	type: 'paragraph',
	id: 'theirs',
	runs: [{ text }],
});
const shown = (editor: Awaited<ReturnType<typeof openEditor>>) => textsOf(coreOf(editor).model);
const reread = async (bytes: Uint8Array) => textsOf((await loadDocument(bytes)).model);

describe('showVersion', () => {
	it('keeps the caret, the unsaved edit and its undo, and saves what both wrote', async () => {
		const file = await fileOf('One', 'Two', 'Three');
		const editor = await openEditor(file);
		const view = viewOf(editor);
		type(view, 'Two', ' mine');
		const unchanged = view.dom.children[2];
		const stored = await changedBySomebody(file, (model) => {
			model.blocks.unshift(inserted('Theirs first'));
			paragraphsOf(model)[3]!.runs[0]!.text = 'Three theirs';
		});

		expect(await show(editor, stored, file)).toBe('steps');
		expect(viewOf(editor)).toBe(view);
		expect(shown(editor)).toEqual(['Theirs first', 'One', 'Two mine', 'Three theirs']);
		expect(view.dom.contains(unchanged!)).toBe(true);
		expect(view.state.selection.from).toBe(placeOf(view, ' mine') + 5);
		expect(editor.dirty).toBe(true);
		expect(await reread(await editor.saveBytes())).toEqual(shown(editor));

		expect(editor.undo()).toBe(true);
		expect(shown(editor)).toEqual(['Theirs first', 'One', 'Two', 'Three theirs']);
		expect(editor.canUndo()).toBe(false);
		expect(editor.redo()).toBe(true);
		expect(shown(editor)).toEqual(['Theirs first', 'One', 'Two mine', 'Three theirs']);
		expect(await reread(await editor.saveBytes())).toEqual(shown(editor));
	});

	it('is saved after a version without own edits, and a save gives the same file', async () => {
		const file = await fileOf('One', 'Two');
		const editor = await openEditor(file);
		const dirty = vi.fn();
		editor.addEventListener('dirty-change', dirty);
		const changes = vi.fn();
		editor.addEventListener('document-change', changes);
		const stored = await changedBySomebody(file, (model) => {
			model.blocks.splice(1, 0, inserted('Between'));
			model.properties = { title: 'Their title' };
		});
		expect(await show(editor, stored)).toBe('steps');
		expect(shown(editor)).toEqual(['One', 'Between', 'Two']);
		expect(coreOf(editor).model.properties?.title).toBe('Their title');
		expect(editor.dirty).toBe(false);
		expect(dirty).not.toHaveBeenCalled();
		expect(changes).toHaveBeenCalledTimes(1);
		expect(await editor.saveBytes()).toEqual(stored);
	});

	it('leaves what others wrote inside text the user undoes', async () => {
		const file = await fileOf('Start', 'End');
		const editor = await openEditor(file);
		const view = viewOf(editor);
		type(view, 'Start', ' my long sentence');
		const mine = await editor.saveBytes();
		const stored = await changedBySomebody(mine, (model) => {
			paragraphsOf(model)[0]!.runs = [{ text: 'Start my very long sentence' }];
		});
		await show(editor, stored);
		expect(shown(editor)).toEqual(['Start my very long sentence', 'End']);
		editor.undo();
		expect(shown(editor)).toEqual(['Startvery ', 'End']);
		editor.redo();
		expect(shown(editor)).toEqual(['Start my very long sentence', 'End']);
		editor.undo();
		expect(shown(editor)).toEqual(['Startvery ', 'End']);
		expect(await reread(await editor.saveBytes())).toEqual(['Startvery ', 'End']);
	});

	it('leaves a paragraph others put between two that the user undoes', async () => {
		const file = await fileOf('Start', 'End');
		const editor = await openEditor(file);
		const view = viewOf(editor);
		const { paragraph: node } = view.state.schema.nodes;
		const at = view.state.doc.child(0).nodeSize;
		view.dispatch(
			view.state.tr.insert(
				at,
				['A', 'B'].map((text) => node!.create(null, view.state.schema.text(text))),
			),
		);
		const mine = await editor.saveBytes();
		expect(await reread(mine)).toEqual(['Start', 'A', 'B', 'End']);
		await show(editor, await changedBySomebody(mine, (model) => model.blocks.splice(2, 0, inserted('T')))); // prettier-ignore
		expect(shown(editor)).toEqual(['Start', 'A', 'T', 'B', 'End']);
		editor.undo();
		expect(shown(editor)).toEqual(['Start', 'T', 'End']);
		expect(await reread(await editor.saveBytes())).toEqual(['Start', 'T', 'End']);
		editor.redo();
		expect(shown(editor)).toEqual(['Start', 'A', 'T', 'B', 'End']);
		editor.undo();
		expect(shown(editor)).toEqual(['Start', 'T', 'End']);
	});

	it('leaves the formatting others gave a paragraph and text the user formatted', async () => {
		const file = await fileOf('One word here', 'End');
		const editor = await openEditor(file);
		const view = viewOf(editor);
		const { state } = view;
		view.dispatch(
			state.tr.setNodeMarkup(0, undefined, { ...state.doc.child(0).attrs, align: 'center' }),
		);
		const at = placeOf(view, 'word');
		view.dispatch(view.state.tr.addMark(at, at + 4, state.schema.marks.font!.create({ size: 20 })));
		const stored = await changedBySomebody(await editor.saveBytes(), (model) => {
			const [first] = paragraphsOf(model);
			first!.spacingAfterTwips = 480 as never;
			first!.runs.find(({ text }) => text === 'word')!.color = '#ff0000';
		});
		await show(editor, stored);
		editor.undo();
		editor.undo();
		expect(editor.canUndo()).toBe(false);
		const [first] = paragraphsOf(coreOf(editor).model);
		expect(first!.align).toBeUndefined();
		expect(first!.spacingAfterTwips).toBe(480);
		const word = first!.runs.find(({ text }) => text === 'word')!;
		expect(word.color).toBe('#ff0000');
	});

	it('gives a paragraph brought back its own place in the file after others added some', async () => {
		const file = await fileOf('One', 'Two', 'Three');
		const editor = await openEditor(file);
		const view = viewOf(editor);
		const from = view.state.doc.child(0).nodeSize;
		view.dispatch(view.state.tr.delete(from, from + view.state.doc.child(1).nodeSize));
		const stored = await changedBySomebody(await editor.saveBytes(), (model) => {
			model.blocks.unshift(inserted('A'), { ...inserted('B'), id: 'b' });
			model.blocks.push({ ...inserted('C'), id: 'c' });
		});
		await show(editor, stored);
		editor.undo();
		expect(shown(editor)).toEqual(['A', 'B', 'One', 'Two', 'Three', 'C']);
		expect(await reread(await editor.saveBytes())).toEqual(shown(editor));
	});

	it('changes cells and rows of a table the user works in', async () => {
		const cells = (...texts: string[]) =>
			`<w:tr>${texts.map((text) => cell(paragraph(run(text)))).join('')}</w:tr>`;
		const { bytes: file } = await template(
			paragraph(run('Top')) + table(cells('a1', 'b1') + cells('a2', 'b2')) + paragraph(run('End')),
		);
		const editor = await openEditor(file);
		type(viewOf(editor), 'b2', ' mine');
		const stored = await changedBySomebody(await editor.saveBytes(), (model) => {
			const [, found] = model.blocks;
			if (found?.type !== 'table') throw new Error('no table');
			const added = structuredClone(found.rows[0]!);
			added.forEach((item, index) => {
				item.paragraphs[0]!.id = `new${index}`;
				item.paragraphs[0]!.runs = [{ text: `n${index}` }];
			});
			found.rows.splice(1, 0, added);
			if (found.rowProperties) found.rowProperties.splice(1, 0, {});
			found.rows[0]![0]!.paragraphs[0]!.runs = [{ text: 'a1 theirs' }];
		});
		expect(await show(editor, stored)).toBe('steps');
		expect(shown(editor)).toEqual(['Top', 'a1 theirs', 'b1', 'n0', 'n1', 'a2', 'b2 mine', 'End']);
		expect(await reread(await editor.saveBytes())).toEqual(shown(editor));
		editor.undo();
		expect(shown(editor)).toEqual(['Top', 'a1 theirs', 'b1', 'n0', 'n1', 'a2', 'b2', 'End']);
	});

	it('can undo the deletion of a picture that the stored file no longer has', async () => {
		const file = await picturePackage(`<w:p>${inlinePicture()}</w:p>${paragraph(run('Text'))}`);
		const editor = await openEditor(file);
		const view = viewOf(editor);
		view.dispatch(view.state.tr.delete(1, 2));
		const stored = await changedBySomebody(await editor.saveBytes(), (model) => {
			model.blocks.push(inserted('Theirs'));
		});
		expect((await loadDocument(stored)).media?.size ?? 0).toBe(0);
		expect(await show(editor, stored)).toBe('steps');
		editor.undo();
		const saved = await loadDocument(await editor.saveBytes());
		expect(saved.media?.size).toBe(1);
		const [picture] = paragraphsOf(saved.model)[0]!.runs.flatMap(({ image }) => image ?? []);
		expect(saved.media!.has(picture!.partName)).toBe(true);
		expect(textsOf(saved.model)).toEqual(['', 'Text', 'Theirs']);
	});

	it('gives up undo steps that name a picture which is another one now', async () => {
		const file = await picturePackage(`<w:p>${inlinePicture()}</w:p>${paragraph(run('Text'))}`);
		const other = await picturePackage(
			`<w:p>${inlinePicture()}</w:p>${paragraph(run('Text and more'))}`,
		);
		const editor = await openEditor(file);
		const view = viewOf(editor);
		type(view, 'Text', '!');
		// The same name with another content, as after an application numbered its pictures anew.
		const { default: JSZip } = await import('jszip');
		const zip = await JSZip.loadAsync(other);
		zip.file('word/media/image1.png', new Uint8Array([1, 2, 3]));
		const stored = await zip.generateAsync({ type: 'uint8array' });
		expect(await show(editor, stored)).toBe('steps');
		view.dispatch(view.state.tr.delete(1, 2));
		expect(undoDepth(view.state)).toBeGreaterThan(0);
		expect(await show(editor, file)).toBe('restarted');
		expect(undoDepth(view.state)).toBe(0);
		expect(shown(editor)).toEqual(['', 'Text']);
	});
});
