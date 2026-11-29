// @vitest-environment jsdom
import { createDocument } from 'ooxml-core/docx';
import { EditorState } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { describe, expect, it } from 'vitest';
import { modelToDoc } from './model-adapter';
import { runStylesPlugin } from './run-styles';
import { applySmallCaps, smallCapsNodes } from './small-caps-dom';
import { renderBlocks } from './story-render';

const model = () => {
	const document = createDocument();
	document.blocks = [
		{
			type: 'paragraph',
			id: 'p',
			runs: [{ text: 'Ab cD', fontSize: 11, smallCaps: true }, { text: 'plain ok' }],
		},
	];
	return document;
};

describe('small caps in the editing view and previews (#450)', () => {
	it('wraps the lowercase letters in capitals at Word size, keeping the source text', () => {
		const nodes = smallCapsNodes('Ab cD', 11);
		expect(nodes.map((node) => node.textContent)).toEqual(['A', 'b c', 'D']);
		const small = nodes[1] as HTMLElement;
		expect(small.className).toBe('dve-small-caps');
		expect(small.style.textTransform).toBe('uppercase');
		// 11 pt gives 9 pt, as in Word's PDF (not 8.8 pt).
		expect(small.style.fontSize).toBe('9pt');
	});

	it('draws a small-caps run of the editing view with its lowercase pieces as capitals', () => {
		const source = model();
		const view = new EditorView(document.createElement('div'), {
			state: EditorState.create({
				doc: modelToDoc(source),
				plugins: [runStylesPlugin(() => source)],
			}),
		});
		const pieces = [...view.dom.querySelectorAll<HTMLElement>('.dve-small-caps')];
		expect(pieces.map((piece) => piece.textContent)).toEqual(['b c']);
		expect(pieces[0]!.style.fontSize).toBe('9pt');
		expect(view.dom.textContent).toBe('Ab cDplain ok');
		view.destroy();
	});

	it('draws the same in a header, footer or note preview', () => {
		const source = model();
		const preview = document.createElement('div');
		preview.append(renderBlocks(source.blocks, source));
		const pieces = [...preview.querySelectorAll<HTMLElement>('.dve-small-caps')];
		expect(pieces.map((piece) => piece.textContent)).toEqual(['b c']);
		expect(pieces[0]!.style.fontSize).toBe('9pt');
		// Text outside a piece is not wrapped twice.
		applySmallCaps(preview, 11);
		expect(preview.querySelectorAll('.dve-small-caps')).toHaveLength(2);
	});
});
