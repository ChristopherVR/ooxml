// @vitest-environment jsdom
// Review > Check Accessibility with findings inside text boxes: the box opens in place, and the fix
// of the body runs in it.
import { describe, expect, it, vi } from 'vitest';
import { checkDocumentAccessibility, type AccessibilityIssue, type Table } from 'ooxml-core/docx';
import { undo } from 'prosemirror-history';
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
import { toggleAccessibilityPane } from './accessibility-pane';
import { boxedIssue } from './accessibility-text-box';

setUpEditors();

const cell = (text: string) =>
	`<w:tc><w:tcPr><w:tcW w:w="1000" w:type="dxa"/></w:tcPr>${paragraph(textRun(text))}</w:tc>`;
const table = `<w:tbl><w:tblPr><w:tblLook w:val="0480" w:firstRow="0" w:firstColumn="1" w:noVBand="1"/></w:tblPr><w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/></w:tblGrid><w:tr>${cell('A')}${cell('B')}</w:tr><w:tr>${cell('C')}${cell('D')}</w:tr></w:tbl>`;
const pale = '<w:r><w:rPr><w:color w:val="DDDDDD"/></w:rPr><w:t>Pale words</w:t></w:r>';
const title = '<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>';
/** A white text box; `warp` bends its text, which is then not edited in place. */
const box = (content: string, warp = '') =>
	`<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="1828800" cy="914400"/><wp:docPr id="70" name="Text Box 70" descr="Box"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></wps:spPr><wps:txbx><w:txbxContent>${content}</w:txbxContent></wps:txbx><wps:bodyPr>${warp}</wps:bodyPr></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice></mc:AlternateContent></w:r>`;

async function openPane(content: string, warp?: string) {
	const opened = await openPackage(
		await packageOf({
			body: paragraph(title + textRun('Title')) + paragraph(box(content, warp)),
			bodyRels: imageRel('rId1', 'media/a.png'),
			parts: { 'word/media/a.png': noisePng(8, 8) },
		}),
	);
	// The rules load with the first check, whose time spaces out the pane's next ones.
	await checkDocumentAccessibility(opened.core.model);
	toggleAccessibilityPane(opened.core);
	const pane = opened.root.querySelector<HTMLElement>('.dve-accessibility-pane')!;
	const finding = (rule: string) =>
		pane.querySelector<HTMLButtonElement>(`button[data-rule="${rule}"]`);
	const fix = (rule: string) =>
		finding(rule)?.parentElement?.querySelector<HTMLButtonElement>('.dve-accessibility-fix');
	const listed = (rule: string) =>
		vi.waitFor(() => expect(finding(rule)).not.toBeNull(), { timeout: 8000 });
	const gone = (rule: string) =>
		vi.waitFor(() => expect(finding(rule)).toBeNull(), { timeout: 12_000 });
	/** The blocks of the text box as they are saved. */
	const saved = async () => {
		const { model } = await opened.save();
		const [, holder] = model.blocks;
		if (holder?.type !== 'paragraph') throw new Error('Expected a paragraph.');
		return holder.runs.find((run) => run.image)!.image!.textBoxContent!.blocks;
	};
	return { ...opened, finding, fix, listed, gone, saved };
}

describe('Check Accessibility inside a text box', () => {
	it('makes hard-to-read text readable', async () => {
		const { core, fix, listed, gone, saved, errors } = await openPane(paragraph(pale));
		await listed('low-contrast');
		fix('low-contrast')!.click();
		const inner = core.parts.activeView()!;
		expect(inner.state.doc.textContent).toBe('Pale words');
		await gone('low-contrast');
		const [first] = await saved();
		expect(first).toMatchObject({ runs: [{ text: 'Pale words', color: '#000000' }] });
		expect(errors).toEqual([]);
	});

	it('describes a picture', async () => {
		const picture = pictureRun({ id: 7 }).replace(' descr="alt 7"', '');
		const { root, fix, listed, saved } = await openPane(paragraph(textRun('A ') + picture));
		await listed('missing-alt-text');
		fix('missing-alt-text')!.click();
		const dialog = root.querySelector<HTMLElement>('.dve-arrange-dialog')!;
		dialog.querySelector('textarea')!.value = 'A chart of tides';
		[...dialog.querySelectorAll('button')].find(({ textContent }) => textContent === 'OK')!.click();
		const [first] = await saved();
		expect(first).toMatchObject({ runs: [{}, { image: { altText: 'A chart of tides' } }] });
	});

	it('names the first row of a table as its header, as one undoable step', async () => {
		const { core, view, fix, listed, saved } = await openPane(table + paragraph(''));
		await listed('no-header-row');
		fix('no-header-row')!.click();
		expect(core.parts.activeView()).toBeUndefined();
		const firstRow = async () => ((await saved())[0] as Table).look?.firstRow;
		expect(await firstRow()).toBe(true);
		undo(view.state, view.dispatch);
		expect(await firstRow()).toBe(false);
	});

	it('goes to the text in the box', async () => {
		const { core, finding, listed } = await openPane(paragraph(textRun('Dark ') + pale));
		await listed('low-contrast');
		finding('low-contrast')!.click();
		const { state } = core.parts.activeView()!;
		expect(state.doc.textBetween(state.selection.from, state.selection.to)).toBe('Pale words');
	});

	it('selects a box that is not edited in place, and offers no fix', async () => {
		const warp = '<a:prstTxWarp prst="textWave1"><a:avLst/></a:prstTxWarp>';
		const { core, view, finding, fix, listed } = await openPane(table + paragraph(''), warp);
		await listed('no-header-row');
		expect(fix('no-header-row')).toBeNull();
		finding('no-header-row')!.click();
		expect(core.parts.activeView()).toBeUndefined();
		expect(view.state.selection).toMatchObject({ node: { attrs: { drawingName: 'Text Box 70' } } });
	});
});

it('leaves a box in a header, or in another box, to the reader', () => {
	const inside = { kind: 'table', tableId: 't', paragraphId: 'p' } as const;
	const issue = (location: object): AccessibilityIssue => ({
		rule: 'no-header-row',
		severity: 'error',
		location: { kind: 'textBox', paragraphId: 'a', index: 0, ...location },
	});
	expect(boxedIssue(issue({ inside }))?.location).toEqual(inside);
	expect(boxedIssue(issue({ inside, story: 'header:0:default' }))).toBeUndefined();
	expect(boxedIssue(issue({}))).toBeUndefined();
});
