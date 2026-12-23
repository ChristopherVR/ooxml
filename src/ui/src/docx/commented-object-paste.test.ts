// @vitest-environment jsdom
// An object copied in the editor and pasted again, with the comment anchored to nothing but it.
import type { Paragraph } from 'ooxml-core/docx';
import { NodeSelection, TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { describe, expect, it } from 'vitest';
import {
	imageRel,
	noisePng,
	openPackage,
	packageOf,
	paragraph,
	pictureRun,
	setUpEditors,
	textRun,
} from './__fixtures__/picture-stories';

setUpEditors();

const M = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const math = (content: string, attributes = '') =>
	`<m:oMath xmlns:m="${M}"${attributes}>${content}</m:oMath>`;
const x = '<m:r><m:t>x</m:t></m:r>';
const named = '<w:bookmarkStart w:id="4" w:name="Named"/>';

const commented = (object: string) =>
	packageOf({
		body:
			paragraph(
				`${textRun('before ')}<w:commentRangeStart w:id="0"/>${object}<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>${textRun(' after')}`,
			) + paragraph(textRun('End')),
		bodyRels:
			imageRel('rId1', 'media/image1.png') +
			'<Relationship Id="rIdC" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>',
		parts: {
			'word/media/image1.png': noisePng(40, 20),
			'word/comments.xml': `<w:comments xmlns:w="${W}"><w:comment w:id="0" w:author="A">${paragraph(textRun('note 0'))}</w:comment></w:comments>`,
		},
	});

/** Selects the only object of `type` and gives the clipboard HTML of a copy. */
function copyObject(view: EditorView, type: string): string {
	let at = -1;
	view.state.doc.descendants((node, pos) => {
		if (node.type.name === type) at = pos;
	});
	view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, at)));
	return view.serializeForClipboard(view.state.selection.content()).dom.innerHTML;
}
function pasteAtEnd(view: EditorView, html: string) {
	const end = view.state.doc.content.size - 1;
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, end)));
	view.pasteHTML(html);
}

describe('an object with a comment of its own, copied and pasted', () => {
	it.each([
		['image', pictureRun({ id: 1 })],
		['equation', math(x)],
	] as const)('the %s brings a copy of the comment', async (type, object) => {
		const opened = await openPackage(await commented(object));
		pasteAtEnd(opened.view, copyObject(opened.view, type));
		const { model } = await opened.save();
		expect(model.comments!.map(({ text }) => text)).toEqual(['note 0', 'note 0']);
		const [first, last] = (model.blocks as Paragraph[]).map(({ runs }) =>
			runs.filter((run) => run[type]).map(({ commentIds }) => commentIds),
		);
		expect([first, last]).toEqual([[[model.comments![0]!.id]], [[model.comments![1]!.id]]]);
		expect(opened.errors).toEqual([]);
	});
});

describe('a pasted equation', () => {
	it('is the one that was cut, without its bookmark', async () => {
		const source = math(`${named}${x}<w:bookmarkEnd w:id="4"/>`, ` xmlns:w="${W}"`);
		const opened = await openPackage(
			await commented(`<m:oMathPara xmlns:m="${M}">${source}</m:oMathPara>`),
		);
		const html = copyObject(opened.view, 'equation');
		opened.view.dispatch(opened.view.state.tr.deleteSelection().setMeta('uiEvent', 'cut'));
		pasteAtEnd(opened.view, html);
		const { model } = await opened.save();
		const [equation] = (model.blocks as Paragraph[]).flatMap(({ runs }) =>
			runs.flatMap((run) => run.equation ?? []),
		);
		expect(equation).toMatchObject({ display: true });
		expect(equation!.omml).toContain('<m:t>x</m:t>');
		expect(equation!.omml).not.toContain('Named');
		expect(model.comments!.map(({ text }) => text)).toEqual(['note 0']);
	});

	it.each([
		['a field', math('<m:r><w:instrText>DDE x</w:instrText></m:r>', ` xmlns:w="${W}"`)],
		['a part of an equation', `<m:r xmlns:m="${M}"><m:t>x</m:t></m:r>`],
		['broken markup', '<m:oMath>'],
	])('of another page is not taken with %s', async (_what, omml) => {
		const opened = await openPackage(await commented(math(x)));
		const span = document.createElement('span');
		span.dataset.docxOmml = omml;
		pasteAtEnd(opened.view, `<p>a${span.outerHTML}b</p>`);
		const last = opened.view.state.doc.lastChild!;
		expect(last.textContent).toBe('Endab');
		last.descendants((node) => expect(node.type.name).toBe('text'));
	});
});
