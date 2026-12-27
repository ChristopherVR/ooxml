// @vitest-environment jsdom
import { readFileSync } from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import {
	createDocument,
	loadDocx,
	resolveNumberingLevel,
	saveDocx,
	type DocumentModel,
} from 'ooxml-core/docx';
import { fieldGuardPlugin } from 'ooxml-core/docx/ui';
import { EditorState, TextSelection } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { docToModel, modelToDoc } from './model-adapter';
import { wordPastePlugin } from './word-paste';

/** HTML Format data Word 16 put on the clipboard, as captured for the core reader's tests. */
const fixture = (name: string): string =>
	readFileSync(
		path.join(import.meta.dirname, `../../../core/docx/__fixtures__/clipboard/${name}.html`),
		'utf8',
	);

const views: EditorView[] = [];
afterEach(() => {
	for (const view of views.splice(0)) view.destroy();
	document.body.innerHTML = '';
	vi.unstubAllGlobals();
});

function editor(model: DocumentModel = createDocument()) {
	vi.stubGlobal('ClipboardEvent', Event);
	const host = document.createElement('div');
	document.body.append(host);
	const doc = modelToDoc(model);
	const view = new EditorView(host, {
		state: EditorState.create({ doc, plugins: [wordPastePlugin(() => model), fieldGuardPlugin()] }),
	});
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 1)));
	views.push(view);
	return { view, model };
}

const paragraphs = (view: EditorView) => {
	const found: Array<{ text: string; attrs: Record<string, unknown> }> = [];
	view.state.doc.descendants((node) => {
		if (node.type.name === 'paragraph') found.push({ text: node.textContent, attrs: node.attrs });
	});
	return found;
};

describe('pasting from Word', () => {
	it('pastes mso-list paragraphs as one real list with its levels', () => {
		const { view, model } = editor();
		view.pasteHTML(fixture('word-numbered'));
		// Pasted into the empty paragraph, the list replaces it rather than following it.
		expect(paragraphs(view)[0]!.text).toBe('Step one');
		const items = paragraphs(view).filter((p) => p.text);
		expect(items.map((p) => [p.text, p.attrs.ilvl])).toEqual([
			['Step one', 0],
			['Sub step a', 1],
			['Sub sub step', 2],
			['Sub step b', 1],
			['Step two', 0],
		]);
		const numId = items[0]!.attrs.numId as number;
		expect(items.every((p) => p.attrs.numId === numId)).toBe(true);
		const catalog = model.numberingCatalog!;
		expect(resolveNumberingLevel(catalog, String(numId), 1)).toMatchObject({
			numFmt: 'lowerLetter',
			lvlText: '%2)',
		});
		// No marker text reaches the document: the list draws its own numbers.
		expect(items[0]!.text).toBe('Step one');
	});

	it('gives each paste its own list', () => {
		const { view } = editor();
		view.pasteHTML(fixture('word-bullets'));
		const first = paragraphs(view).find((p) => p.text === 'First bullet')!.attrs.numId;
		view.pasteHTML(fixture('word-bullets'));
		const ids = new Set(
			paragraphs(view)
				.filter((p) => p.text === 'First bullet')
				.map((p) => p.attrs.numId),
		);
		expect(ids.size).toBe(2);
		expect(ids.has(first)).toBe(true);
	});

	it('applies the styles the document defines and keeps Word-only run formatting', () => {
		const { view, model } = editor();
		view.pasteHTML(fixture('word-styles'));
		const byText = new Map(paragraphs(view).map((p) => [p.text, p.attrs.style]));
		expect(byText.get('Clipboard Heading')).toBe('Heading1');
		expect(byText.get('Second level heading')).toBe('Heading2');
		// The new document has no Quote or Callout Text style: they paste as Normal text.
		expect(byText.get('A quoted paragraph.')).toBe('');
		const runs = docToModel(view.state.doc, model).blocks.flatMap((block) =>
			block.type === 'paragraph' ? block.runs : [],
		);
		const run = (text: string) => runs.find((r) => r.text === text);
		expect(run('bold')).toMatchObject({ bold: true });
		expect(run('small caps')).toMatchObject({ smallCaps: true });
		expect(run('double struck')).toMatchObject({ doubleStrike: true, highlight: 'yellow' });
		expect(run('double struck')?.strike).toBeUndefined();
		expect(run('double underline')).toMatchObject({ underline: true, underlineStyle: 'double' });
		expect(run('red')).toMatchObject({ color: '#ff0000' });
	});

	const wordHtml = (body: string) =>
		`<html xmlns:w="urn:schemas-microsoft-com:office:word"><body><!--StartFragment-->${body}<!--EndFragment--></body></html>`;
	const field = (code: string, result: string) =>
		`<!--[if supportFields]><span style='mso-element:field-begin'></span> ${code} <span style='mso-element:field-separator'></span><![endif]-->${result}<!--[if supportFields]><span style='mso-element:field-end'></span><![endif]-->`;
	const bodyRuns = (view: EditorView, model: DocumentModel) =>
		docToModel(view.state.doc, model).blocks.flatMap((block) =>
			block.type === 'paragraph' ? block.runs : [],
		);

	it('keeps a whole field: its code, its result and its markers', async () => {
		const { view, model } = editor();
		view.pasteHTML(fixture('word-table-notes'));
		const runs = bodyRuns(view, model);
		expect(runs.map((r) => r.text).join('')).toContain('Page 1');
		expect(runs.flatMap((r) => (r.fieldChar ? [r.fieldChar] : []))).toEqual([
			'begin',
			'separate',
			'end',
		]);
		expect(runs.find((r) => r.fieldCode !== undefined)?.fieldCode).toBe(' PAGE ');
		expect(runs.find((r) => r.field)).toMatchObject({ text: '1', field: { instr: 'PAGE' } });
		// The field code never reaches the text.
		expect(runs.map((r) => r.text).join('')).not.toContain('PAGE');
		const bytes = await saveDocx(docToModel(view.state.doc, model));
		const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
		expect(xml).toMatch(/<w:instrText[^>]*> PAGE <\/w:instrText>/);
	});

	it('pastes only the result of a cut-off field and of one that reaches outside the document', () => {
		for (const html of [
			field('DDEAUTO cmd "/c calc"', 'result'),
			field('INCLUDEPICTURE "https://example.com/a.png"', 'result'),
			// oxlint-disable-next-line security/no-regex-markup-removal -- cuts the end off a field on purpose
			field('PAGE', 'result').replace(/<!--(?:(?!-->).)*field-end(?:(?!-->).)*-->/, ''),
		]) {
			const { view, model } = editor();
			view.pasteHTML(wordHtml(`<p class=MsoNormal>${html}</p>`));
			const runs = bodyRuns(view, model);
			expect(runs.map((r) => r.text).join('')).toBe('result');
			expect(runs.some((r) => r.field || r.fieldChar || r.fieldCode !== undefined)).toBe(false);
		}
	});

	it('hands a story editor the styles its paste brought, once, and only those in use', () => {
		vi.stubGlobal('ClipboardEvent', Event);
		const model = createDocument();
		const added = vi.fn();
		const view = new EditorView(document.body.appendChild(document.createElement('div')), {
			state: EditorState.create({
				doc: modelToDoc(model),
				plugins: [wordPastePlugin(() => model, undefined, undefined, added)],
			}),
		});
		views.push(view);
		view.pasteHTML(fixture('word-styles'));
		expect(added).toHaveBeenCalledTimes(1);
		const names = Object.values(added.mock.calls[0]![0].paragraphStyles.styles).map(
			(style) => (style as { name?: string }).name,
		);
		expect(names).toContain('Callout Text');
		view.dispatch(view.state.tr.insertText('x', 1));
		expect(added).toHaveBeenCalledTimes(1);
	});

	it('leaves HTML from elsewhere to the normal parser', () => {
		const { view, model } = editor();
		view.pasteHTML('<p>Web <b>text</b></p><ul><li>not Word</li></ul>');
		expect(model.numberingCatalog).toBeUndefined();
		expect(paragraphs(view).map((p) => p.text)).toContain('Web text');
	});
});

describe('saving pasted Word content', () => {
	it('writes the pasted list and styles to the package', async () => {
		// The editor saves through the loaded package, as a new document does after New.
		const loaded = await loadDocx(await saveDocx(createDocument()));
		const { view, model } = editor(loaded.model);
		view.pasteHTML(fixture('word-numbered'));
		view.pasteHTML(fixture('word-styles'));
		const zip = await JSZip.loadAsync(await loaded.save(docToModel(view.state.doc, model)));
		const numbering = await zip.file('word/numbering.xml')!.async('string');
		expect(numbering).toContain('<w:numFmt w:val="lowerLetter"/>');
		expect(numbering).toContain('<w:lvlText w:val="%2)"/>');
		const xml = await zip.file('word/document.xml')!.async('string');
		expect(xml).toMatch(/<w:numPr><w:ilvl w:val="2"\/><w:numId w:val="\d+"\/><\/w:numPr>/);
		expect(xml).toContain('<w:pStyle w:val="Heading2"/>');
		// Normal is the default: a pasted Normal paragraph needs no style of its own.
		expect(xml).not.toContain('<w:pStyle w:val="Normal"/>');
		expect(xml).toContain('<w:smallCaps/>');
	});
});
