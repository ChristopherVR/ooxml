// @vitest-environment jsdom
// Editing a paragraph with nested inline content controls keeps the outer controls on its runs, so
// Print Layout still draws every tag after the edit (issue 374).
import JSZip from 'jszip';
import { DOMParser, DOMSerializer } from 'prosemirror-model';
import { EditorState, TextSelection } from 'prosemirror-state';
import { expect, it } from 'vitest';
import { loadDocx } from 'ooxml-core/docx';
import { insertContentControl, toggleCheckboxControl } from 'ooxml-core/docx/ui';
import { createFakeMeasurer, layoutDocumentModel } from 'ooxml-core/docx/layout';
import { docToModel, modelToDoc } from './model-adapter';
import { schema } from './schema';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const W15 = 'http://schemas.microsoft.com/office/word/2012/wordml';
const sdt = (name: string, id: number, content: string) =>
	`<w:sdt><w:sdtPr><w:alias w:val="${name}"/><w:id w:val="${id}"/><w15:appearance w15:val="tags"/></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;

it('keeps the outer content control tags after an edit', async () => {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}" xmlns:w15="${W15}"><w:body><w:p>${run('Lorem ')}${sdt('Outer', 2, sdt('Inner', 1, run('ipsum')) + run(' sit'))}</w:p><w:sectPr/></w:body></w:document>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const state = EditorState.create({ schema, doc: modelToDoc(model) });
	const edited = state.apply(state.tr.insertText('X', 3));
	const result = docToModel(edited.doc, model);
	const { pages } = layoutDocumentModel(result, createFakeMeasurer());
	const block = pages[0]!.columns[0]!.blocks[0]!;
	if (block.kind !== 'paragraph') throw new Error('Expected paragraph');
	const tags = block.lines.flatMap((line) =>
		line.fragments.flatMap((fragment) =>
			fragment.contentControlTag ? [`${fragment.contentControlTag}:${fragment.text}`] : [],
		),
	);
	expect(tags).toEqual(['start:Outer', 'start:Inner', 'end:', 'end:']);
});

async function load(paragraph: string) {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}" xmlns:w15="${W15}"><w:body><w:p>${paragraph}</w:p><w:sectPr/></w:body></w:document>`,
	);
	const loaded = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	return { loaded, doc: modelToDoc(loaded.model) };
}
/** The controls and text of the saved paragraph: `[Outer:a[checkbox:x]]`. */
async function savedShape(bytes: Uint8Array) {
	const zip = await JSZip.loadAsync(bytes);
	const xml = await zip.file('word/document.xml')!.async('string');
	const walk = (node: Element): string =>
		Array.from(node.children)
			.map((child) => {
				if (child.localName === 't') return child.textContent;
				if (child.localName !== 'sdt') return walk(child);
				const pr = child.children[0]!;
				const alias = Array.from(pr.children).find((e) => e.localName === 'alias');
				const name = alias?.getAttribute('w:val') ?? pr.lastElementChild?.localName;
				return `[${name}:${walk(child.children[child.children.length - 1]!)}]`;
			})
			.join('');
	return walk(new window.DOMParser().parseFromString(xml, 'text/xml').documentElement);
}

it('saves a control inserted in another control, and one ticked in it', async () => {
	const { loaded, doc } = await load(`${run('x')}${sdt('Outer', 2, run('ab'))}`);
	let state = EditorState.create({ schema, doc, selection: TextSelection.create(doc, 3) });
	state = state.apply(insertContentControl(state, 'checkbox')!);
	const id = docToModel(state.doc, loaded.model)
		.blocks.flatMap((block) => (block.type === 'paragraph' ? block.runs : []))
		.find((item) => item.contentControl?.kind === 'checkbox')!.contentControl!.id;
	state = state.apply(toggleCheckboxControl(state, id)!);
	Object.assign(loaded.model, docToModel(state.doc, loaded.model));
	const bytes = await loaded.save();
	expect(await savedShape(bytes)).toBe('x[Outer:a[checkbox:☒]b]');
	const again = (await loadDocx(bytes)).model.blocks[0]!;
	expect(
		again.type === 'paragraph' && again.runs.map((r) => r.outerContentControls?.length),
	).toEqual([undefined, undefined, 1, undefined]);
});

it('keeps the controls around one in copied HTML', async () => {
	const { doc } = await load(sdt('Outer', 2, run('a') + sdt('Inner', 1, run('b'))));
	const holder = document.createElement('div');
	holder.append(DOMSerializer.fromSchema(schema).serializeFragment(doc.content));
	const back = DOMParser.fromSchema(schema).parse(holder);
	expect(back.firstChild!.child(1).marks).toEqual(doc.firstChild!.child(1).marks);
});
