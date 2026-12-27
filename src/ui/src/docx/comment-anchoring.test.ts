// @vitest-environment jsdom
// Comment ranges in the editor behave as Word's: edges, deletion, paste, split and the save.
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { afterEach, describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx, type DocumentModel } from 'ooxml-core/docx';
import { Slice } from 'prosemirror-model';
import { TextSelection } from 'prosemirror-state';
import { splitBlock } from 'prosemirror-commands';
import { undo } from 'prosemirror-history';
import type { EditorView } from 'prosemirror-view';
import { acceptAllChanges, rejectAllChanges } from 'ooxml-core/docx/ui';
import { DocxEditorElement } from './index';
import './index';

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const start = (id: number) => `<w:commentRangeStart w:id="${id}"/>`;
const end = (id: number) =>
	`<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`;

async function docx(body: string, ids = [0]): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document ${NS}><w:body>${body}<w:sectPr/></w:body></w:document>`,
	);
	zip.file(
		'word/comments.xml',
		`<w:comments ${NS}>${ids
			.map(
				(id) => `<w:comment w:id="${id}" w:author="A"><w:p>${run(`note ${id}`)}</w:p></w:comment>`,
			)
			.join('')}</w:comments>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}

const editors: DocxEditorElement[] = [];
afterEach(() => {
	for (const editor of editors.splice(0)) editor.remove();
});
async function open(bytes: Uint8Array) {
	const loaded = await loadDocx(bytes);
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	editor.documentModel = loaded.model;
	document.body.append(editor);
	editors.push(editor);
	const view = (editor as unknown as { view: EditorView }).view;
	return { editor, view, loaded };
}
const bodyOf = async (bytes: Uint8Array) =>
	(await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string'))
		.replace(/^[\s\S]*?<w:body>/, '')
		.replace(/<w:sectPr[\s\S]*$/, '');
/** The document position of `text` in the view's first paragraph. */
const at = (view: EditorView, text: string) =>
	1 + view.state.doc.child(0).textContent.indexOf(text);
const comments = (editor: DocxEditorElement): DocumentModel['comments'] =>
	editor.documentModel!.comments ?? [];

describe('comment ranges in the editor', () => {
	it('opens and saves points, edges in empty paragraphs and whole-table ranges unchanged', async () => {
		for (const bytes of [
			await docx(
				`<w:p>${run('Hello ')}${start(0)}${end(0)}${run('world')}</w:p><w:p>${start(1)}${end(1)}</w:p>`,
				[0, 1],
			),
			new Uint8Array(
				readFileSync(
					path.join(
						import.meta.dirname,
						'../../../core/docx/__fixtures__/word-comment-whole-table.docx',
					),
				),
			),
		]) {
			const { editor } = await open(bytes);
			expect(await editor.saveBytes()).toEqual(bytes);
		}
	});

	it('keeps text typed at either edge outside the range and text typed inside in it', async () => {
		const { editor, view } = await open(
			await docx(`<w:p>${run('aaa ')}${start(0)}${run('bbb')}${end(0)}${run(' ccc')}</w:p>`),
		);
		const after = at(view, ' ccc');
		view.dispatch(view.state.tr.insertText('Z', after));
		view.dispatch(view.state.tr.insertText('Y', at(view, 'bbb') + 1));
		view.dispatch(view.state.tr.insertText('X', at(view, 'bYbb')));
		expect(await bodyOf(await editor.saveBytes())).toContain(
			`<w:t>aaa X</w:t></w:r>${start(0)}<w:r><w:t>bYbb</w:t></w:r>${end(0)}<w:r><w:t>Z ccc</w:t>`,
		);
	});

	it('deletes the comment with all of its text, and undo brings both back', async () => {
		const { editor, view } = await open(
			await docx(`<w:p>${run('aaa ')}${start(0)}${run('bbb')}${end(0)}${run(' ccc')}</w:p>`),
		);
		const from = at(view, 'bbb');
		view.dispatch(view.state.tr.delete(from, from + 2));
		expect(comments(editor)).toHaveLength(1);
		view.dispatch(view.state.tr.delete(from, from + 1));
		expect(comments(editor)).toHaveLength(0);
		expect(await bodyOf(await editor.saveBytes())).not.toContain('comment');
		undo(view.state, view.dispatch);
		expect(comments(editor)).toHaveLength(1);
		expect(await bodyOf(await editor.saveBytes())).toContain(
			`${start(0)}<w:r><w:t>bbb</w:t></w:r>`,
		);
	});

	it('keeps a cut comment for its paste, and copies a comment whose whole range is pasted', async () => {
		const { editor, view } = await open(
			await docx(`<w:p>${run('aaa ')}${start(0)}${run('bbb')}${end(0)}${run(' ccc')}</w:p>`),
		);
		const from = at(view, 'bbb');
		const whole = view.state.doc.slice(from, from + 3);
		const part = view.state.doc.slice(from + 1, from + 3);
		const paste = (slice: Slice, pos: number) =>
			view.dispatch(
				view.state.tr
					.setSelection(TextSelection.create(view.state.doc, pos))
					.replaceSelection(slice)
					.setMeta('uiEvent', 'paste'),
			);
		paste(part, view.state.doc.child(0).nodeSize - 1);
		expect(comments(editor)).toHaveLength(1);
		paste(whole, view.state.doc.child(0).nodeSize - 1);
		expect(comments(editor)).toHaveLength(2);
		expect(comments(editor)![1]!.text).toBe('note 0');
		const saved = await loadDocx(await editor.saveBytes());
		const ids = (saved.model.blocks[0] as { runs: { text: string; commentIds?: string[] }[] }).runs
			.filter((item) => item.commentIds)
			.map((item) => `${item.text}:${item.commentIds}`);
		expect(ids).toEqual(['bbb:0', 'bbb:1']);
		// A cut keeps the comment, which the paste puts back.
		view.dispatch(view.state.tr.delete(from, from + 3).setMeta('uiEvent', 'cut'));
		expect(comments(editor)).toHaveLength(2);
		paste(whole, 1);
		expect((await loadDocx(await editor.saveBytes())).model.comments).toHaveLength(2);
	});

	it('keeps one range when a paragraph is split inside it', async () => {
		const { editor, view } = await open(
			await docx(`<w:p>${run('aaa ')}${start(0)}${run('bbbb')}${end(0)}${run(' ccc')}</w:p>`),
		);
		view.dispatch(
			view.state.tr.setSelection(TextSelection.create(view.state.doc, at(view, 'bbbb') + 2)),
		);
		splitBlock(view.state, view.dispatch);
		const xml = await bodyOf(await editor.saveBytes());
		expect(xml.match(/<w:commentRangeStart /g)).toHaveLength(1);
		expect(xml).toContain(`${start(0)}<w:r><w:t>bb</w:t></w:r></w:p>`);
		expect(xml).toContain(`<w:r><w:t>bb</w:t></w:r>${end(0)}`);
	});
	it('keeps the comment of text whose deletion is tracked until that is accepted', async () => {
		const bytes = await docx(
			`<w:p>${run('aaa ')}${start(0)}${run('bbb')}${end(0)}${run(' ccc')}</w:p><w:p>${run('ddd')}</w:p>`,
		);
		for (const whole of [false, true]) {
			const { editor, view } = await open(bytes);
			view.dispatch(view.state.tr.setDocAttribute('trackChanges', true));
			const from = at(view, 'bbb');
			view.dispatch(
				whole
					? view.state.tr.delete(0, view.state.doc.child(0).nodeSize)
					: view.state.tr.delete(from, from + 3),
			);
			expect(view.state.doc.textContent).toBe('aaa bbb cccddd');
			expect(await bodyOf(await editor.saveBytes())).toContain('<w:delText>bbb</w:delText>');
			expect(comments(editor)).toHaveLength(1);
			acceptAllChanges(view);
			expect(view.state.doc.textContent).toBe(whole ? 'ddd' : 'aaa  cccddd');
			expect(comments(editor)).toHaveLength(0);
		}
	});
	it('resolving a change that takes the whole range deletes the comment, as Word does', async () => {
		const tracked = (kind: 'del' | 'ins', text: string) =>
			`<w:${kind} w:id="9" w:author="B" w:date="2026-12-10T00:00:00Z"><w:r><w:${kind === 'del' ? 'delText' : 't'}>${text}</w:${kind === 'del' ? 'delText' : 't'}></w:r></w:${kind}>`;
		for (const [kind, resolve, kept] of [
			['del', acceptAllChanges, 0],
			['del', rejectAllChanges, 1],
			['ins', rejectAllChanges, 0],
			['ins', acceptAllChanges, 1],
		] as const) {
			const { editor, view } = await open(
				await docx(
					`<w:p>${run('aaa ')}${start(0)}${tracked(kind, 'bbb')}${end(0)}${run(' ccc')}</w:p>`,
				),
			);
			expect(resolve(view)).toBe(true);
			expect(comments(editor)).toHaveLength(kept);
		}
		// Part of the range: the comment stays on the text left.
		const { editor, view } = await open(
			await docx(`<w:p>${run('aaa ')}${start(0)}${tracked('del', 'bb')}${run('b')}${end(0)}</w:p>`),
		);
		acceptAllChanges(view);
		expect(comments(editor)).toHaveLength(1);
		expect(await bodyOf(await editor.saveBytes())).toContain(`${start(0)}<w:r><w:t>b</w:t></w:r>`);
	});
});
