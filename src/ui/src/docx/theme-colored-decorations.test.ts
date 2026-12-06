// @vitest-environment jsdom
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { createDocument, parseTheme, type DocumentModel } from 'ooxml-core/docx';
import { EditorState } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { describe, expect, it } from 'vitest';
import { docToModel, modelToDoc } from './model-adapter';
import { paragraphStylesPlugin } from './paragraph-styles';
import { setShading } from './paragraph-decoration';
import { runStylesPlugin } from './run-styles';

const THEME = readFileSync(
	join(process.cwd(), '../core/docx/__fixtures__/word-theme-native.xml'),
	'utf8',
);

function editor() {
	const model: DocumentModel = createDocument();
	model.theme = parseTheme(THEME);
	model.blocks = [
		{
			type: 'paragraph',
			id: 'p1',
			shadingFill: '#FF00FF',
			shadingThemeFill: { token: 'accent2', shade: 0x56 / 255 },
			runs: [
				{
					text: 'Underlined',
					underline: true,
					underlineColor: '#FF00FF',
					underlineColorTheme: { token: 'accent1', tint: 0x5b / 255 },
				},
			],
		},
	];
	const view = new EditorView(document.createElement('div'), {
		state: EditorState.create({
			doc: modelToDoc(model),
			plugins: [paragraphStylesPlugin(() => model), runStylesPlugin(() => model)],
		}),
	});
	const paragraph = () => view.dom.querySelector('p')!.style.backgroundColor;
	const underline = () =>
		Array.from(
			view.dom.querySelectorAll<HTMLElement>('p span'),
			(span) => span.style.textDecorationColor,
		).filter(Boolean);
	return { model, view, paragraph, underline };
}

// The colours Word 16 caches for these references (`word-theme-tints.json`).
describe('theme-coloured paragraph shading and underlines in the editor', () => {
	it('paints the theme colour over the stale cached one', () => {
		const { paragraph, underline } = editor();
		expect(paragraph()).toBe('rgb(88, 40, 7)');
		expect(underline()).toContain('rgb(188, 204, 234)');
	});

	it('repaints when the document theme changes and keeps the references', () => {
		const { model, view, paragraph, underline } = editor();
		model.theme = parseTheme(
			THEME.replace(
				/<a:accent1>.*?<\/a:accent1><a:accent2>.*?<\/a:accent2>/,
				'<a:accent1><a:srgbClr val="196B24" /></a:accent1><a:accent2><a:srgbClr val="0F9ED5" /></a:accent2>',
			),
		);
		view.dispatch(view.state.tr.setMeta('theme', true));
		expect(paragraph()).toBe('rgb(5, 53, 71)');
		expect(underline()).toContain('rgb(145, 229, 156)');
		const saved = docToModel(view.state.doc, model);
		const block = saved.blocks[0]!;
		expect(block.type === 'paragraph' && block.shadingThemeFill?.token).toBe('accent2');
		expect(block.type === 'paragraph' && block.runs[0]!.underlineColorTheme?.token).toBe('accent1');
	});

	it('drops the theme colour when the user picks a shading colour', () => {
		const { model, view, paragraph } = editor();
		setShading(view, '#00FF00');
		expect(paragraph()).toBe('rgb(0, 255, 0)');
		const block = docToModel(view.state.doc, model).blocks[0]!;
		expect(block.type === 'paragraph' && block.shadingThemeFill).toBeUndefined();
	});
});
