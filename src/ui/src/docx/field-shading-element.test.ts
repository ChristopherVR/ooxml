// @vitest-environment jsdom
import { afterEach, expect, it } from 'vitest';
import { createDocument } from 'ooxml-core/docx';
import type { DocxDecoration, DocxFieldShading } from 'ooxml-core/docx/ui';
import { registerDocxEditor, type DocxEditorElement } from './index';

registerDocxEditor();
afterEach(() => document.body.replaceChildren());

it('keeps field shading off by default and reads any other value as never', () => {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	editor.documentModel = createDocument();
	document.body.append(editor);
	expect(editor.fieldShading).toBe('never');
	editor.fieldShading = 'selected';
	expect(editor.fieldShading).toBe('selected');
	editor.fieldShading = 'sometimes' as DocxFieldShading;
	expect(editor.fieldShading).toBe('never');
});

it('takes a copy of the decorations, and none for anything but a list', () => {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	editor.documentModel = createDocument();
	document.body.append(editor);
	expect(editor.decorations).toEqual([]);
	const list: DocxDecoration[] = [{ target: { paragraphId: 'p0' }, className: 'to-check' }];
	editor.decorations = list;
	list.push({ target: { paragraphId: 'p1' }, className: 'later' });
	expect(editor.decorations).toEqual([{ target: { paragraphId: 'p0' }, className: 'to-check' }]);
	editor.decorations = null as unknown as DocxDecoration[];
	expect(editor.decorations).toEqual([]);
});
