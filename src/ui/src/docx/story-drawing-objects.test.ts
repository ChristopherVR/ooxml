// @vitest-environment jsdom
// No shape gets into a footnote, an endnote or a text box: Word opens no such file, or cannot save it.
import { newChartImage, newDocxChart } from 'ooxml-core/docx';
import { runToInlineNodes } from 'ooxml-core/docx/ui';
import { NodeSelection, TextSelection } from 'prosemirror-state';
import { undo } from 'prosemirror-history';
import type { EditorView } from 'prosemirror-view';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import {
	everyStory,
	openPackage,
	openStory,
	packageOf,
	paragraph,
	setUpEditors,
	textRun,
} from './__fixtures__/picture-stories';
import { prepareCopy } from './paste-tools';
import { insertTextBox } from './text-box-commands';

setUpEditors();

// A paste scrolls to the caret, and jsdom has no layout.
const LAYOUT = {
	getClientRects: () => [new DOMRect()],
	getBoundingClientRect: () => new DOMRect(),
};
const names = Object.keys(LAYOUT) as (keyof typeof LAYOUT)[];
const before = names.map((name) => Object.getOwnPropertyDescriptor(Range.prototype, name));
beforeAll(() => void Object.assign(Range.prototype, LAYOUT));
afterAll(() =>
	names.forEach((name, at) => {
		if (before[at]) Object.defineProperty(Range.prototype, name, before[at]);
		else Reflect.deleteProperty(Range.prototype, name);
	}),
);

const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const WPG = 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup';
const SIZE = 'cx="1828800" cy="914400"';
const XFRM = `<a:xfrm><a:off x="0" y="0"/><a:ext ${SIZE}/></a:xfrm>`;
const BOX = `<wps:txbx><w:txbxContent>${paragraph(textRun('In the box'))}</w:txbxContent></wps:txbx>`;
const SHADOW =
	'<a:effectLst><a:outerShdw blurRad="5"><a:srgbClr val="000000"/></a:outerShdw></a:effectLst>';
const wsp = (text = '', look = '') =>
	`<wps:wsp><wps:cNvSpPr/><wps:spPr>${XFRM}<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>${look}</wps:spPr>${text}<wps:bodyPr/></wps:wsp>`;
const group = (members: string) =>
	`<wpg:wgp xmlns:wpg="${WPG}"><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext ${SIZE}/><a:chOff x="0" y="0"/><a:chExt ${SIZE}/></a:xfrm></wpg:grpSpPr>${members}</wpg:wgp>`;
const drawing = (graphic: string, uri = WPS) =>
	`<w:r><w:drawing><wp:inline><wp:extent ${SIZE}/><wp:docPr id="70" name="Object 70"/><a:graphic><a:graphicData xmlns:wps="${WPS}" uri="${uri}">${graphic}</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
const nested = (member: string) =>
	group(
		`<wpg:grpSp><wpg:cNvPr id="3" name="g"/><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext ${SIZE}/><a:chOff x="0" y="0"/><a:chExt ${SIZE}/></a:xfrm></wpg:grpSpPr>${member}</wpg:grpSp>`,
	);

const images = (view: EditorView) => {
	let count = 0;
	view.state.doc.descendants(({ type }) => void (count += type.name === 'image' ? 1 : 0));
	return count;
};
const caretAtEnd = ({ state, dispatch }: EditorView) =>
	dispatch(state.tr.setSelection(TextSelection.atEnd(state.doc)));

/** What is copied when all of a document with `object` is. */
async function copied(object: string, around = (run: string) => paragraph(run)) {
	const from = await openPackage(
		await packageOf({ body: around(textRun('Words ') + object), bodyRels: '' }),
	);
	const { doc } = from.view.state;
	from.view.dispatch(
		from.view.state.tr.setSelection(TextSelection.create(doc, 1, doc.content.size - 1)),
	);
	return from.view.serializeForClipboard(from.view.state.selection.content()).dom.innerHTML;
}
async function pasted(html: string, view: EditorView) {
	await prepareCopy(view, html, undefined, () => true);
	caretAtEnd(view);
	const before = images(view);
	view.pasteHTML(html);
	return images(view) - before;
}

describe('the editor of a note or a text box', () => {
	const table = (run: string) =>
		`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${paragraph(run)}</w:tc></w:tr></w:tbl>${paragraph(textRun('after'))}`;

	it.each([
		['a shape', drawing(wsp())],
		['a shape with text', drawing(wsp(BOX))],
		['one that only its markup describes', drawing(wsp(BOX, SHADOW))],
		['a box without text', drawing(wsp(BOX.replace('In the box', '')))],
		['a member of a group', drawing(group(wsp() + wsp(BOX)), WPG)],
		['a member of a group in a group', drawing(nested(wsp(BOX)), WPG)],
	])('takes the text and not %s', async (_name, object) => {
		const target = await openPackage(await everyStory());
		const html = await copied(object);
		for (const story of ['footnote', 'endnote'] as const) {
			const view = openStory(target, story);
			target.errors.length = 0;
			expect(await pasted(html, view)).toBe(0);
			expect(view.state.doc.textContent).toContain('Words');
			expect(target.errors).toHaveLength(1);
			expect(target.errors[0]).toMatch(/could not be pasted/);
		}
		// A header may have one, and so may the text itself.
		expect(await pasted(html, openStory(target, 'header'))).toBe(1);
		expect(await pasted(html, target.view)).toBe(1);
	});

	it('takes the text of a table, and not the shape in it', async () => {
		const target = await openPackage(await everyStory());
		const view = openStory(target, 'footnote');
		expect(await pasted(await copied(drawing(wsp(BOX)), table), view)).toBe(0);
		expect(target.errors).toHaveLength(1);
	});

	it('takes a chart', async () => {
		const target = await openPackage(await everyStory());
		const from = await openPackage(await everyStory());
		const run = { text: '', image: newChartImage(newDocxChart()) };
		const [chart] = runToInlineNodes(run, from.view.state.schema);
		from.view.dispatch(from.view.state.tr.insert(1, chart!));
		const { doc, tr } = from.view.state;
		from.view.dispatch(tr.setSelection(NodeSelection.create(doc, 1)));
		const html = from.view.serializeForClipboard(from.view.state.selection.content()).dom.innerHTML;
		expect(await pasted(html, openStory(target, 'endnote'))).toBe(1);
		expect(target.errors).toEqual([]);
	});

	it('refuses one that a command puts there', async () => {
		const target = await openPackage(await everyStory());
		const view = openStory(target, 'footnote');
		const settings = { lines: ['New'], widthPx: 90, heightPx: 40, border: true };
		const before = images(view);
		insertTextBox(view, settings);
		expect(images(view)).toBe(before);
		expect(target.errors).toHaveLength(1);
		const body = images(target.view);
		insertTextBox(target.view, settings);
		expect(images(target.view)).toBe(body + 1);
	});

	it('leaves one that the file has there, which can move, go and come back', async () => {
		const note = `<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><w:footnote w:id="1">${paragraph(textRun('A note ') + drawing(wsp(BOX)) + textRun(' ends'))}</w:footnote></w:footnotes>`;
		const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
		const target = await openPackage(
			await packageOf({
				body: paragraph('<w:r><w:footnoteReference w:id="1"/></w:r>'),
				bodyRels: `<Relationship Id="rNotes" Type="${R}/footnotes" Target="footnotes.xml"/>`,
				parts: { 'word/footnotes.xml': note },
			}),
		);
		const view = openStory(target, 'footnote');
		expect(images(view)).toBe(1);
		let at = -1;
		view.state.doc.descendants(({ type }, pos) => void (type.name === 'image' && (at = pos)));
		const node = view.state.doc.nodeAt(at)!;
		view.dispatch(view.state.tr.delete(at, at + 1).insert(1, node));
		expect(view.state.doc.nodeAt(1)!.type.name).toBe('image');
		view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, 1)));
		view.dispatch(view.state.tr.deleteSelection());
		expect(images(view)).toBe(0);
		undo(view.state, view.dispatch);
		expect(images(view)).toBe(1);
		expect(target.errors).toEqual([]);
	});
});
