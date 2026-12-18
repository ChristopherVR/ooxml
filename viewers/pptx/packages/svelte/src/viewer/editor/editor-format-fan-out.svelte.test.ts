import type { PptxElement } from 'pptx-viewer-core';
import { describe, expect, it } from 'vitest';

import { EditorState } from './editor-state.svelte';

const shape = (id: string, fill: string, extra: Record<string, unknown> = {}): PptxElement =>
	({
		id,
		type: 'shape',
		shapeType: 'rect',
		x: 0,
		y: 0,
		width: 10,
		height: 10,
		shapeStyle: { fillColor: fill, strokeColor: '#000000' },
		...extra,
	}) as unknown as PptxElement;

function setup(): EditorState {
	const editor = new EditorState({ getCurrent: () => 0, getHandler: () => null });
	editor.editable = true;
	editor.setSlides([
		{
			id: 's1',
			rId: 'rId1',
			slideNumber: 1,
			elements: [
				shape('a', '#111111'),
				shape('b', '#222222'),
				shape('c', '#333333', { locks: { noMove: true } }),
			],
			notes: '',
		},
	]);
	editor.selection.setAll(['a', 'b', 'c']);
	return editor;
}

const fill = (editor: EditorState, id: string): unknown =>
	(editor.elementById(id) as unknown as { shapeStyle: { fillColor: string } }).shapeStyle.fillColor;

describe('svelte Format pane multi-selection edits', () => {
	it('leaves the other elements alone for a plain element patch', () => {
		const editor = setup();
		editor.applyElementPatch('a', { shapeStyle: { fillColor: '#ff0000' } } as Partial<PptxElement>);
		expect(fill(editor, 'b')).toBe('#222222');
	});

	it('applies a Format pane edit to every unlocked selected element as one undo step', () => {
		const editor = setup();
		editor.applyFormatPatch('a', {
			shapeStyle: { fillColor: '#ff0000', strokeColor: '#000000' },
		} as Partial<PptxElement>);
		expect(fill(editor, 'a')).toBe('#ff0000');
		expect(fill(editor, 'b')).toBe('#ff0000');
		expect(fill(editor, 'c')).toBe('#333333');
		editor.undo();
		expect(fill(editor, 'a')).toBe('#111111');
		expect(fill(editor, 'b')).toBe('#222222');
	});
});
