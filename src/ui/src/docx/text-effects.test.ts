// @vitest-environment jsdom
// Home > Text Effects and Typography in the mounted editor with its full set of plugins.
import JSZip from 'jszip';
import { loadDocx, type DocumentModel, type Paragraph } from 'ooxml-core/docx';
import { undo } from 'prosemirror-history';
import { TextSelection } from 'prosemirror-state';
import { describe, expect, it, vi } from 'vitest';
import type { DocxEditorElement } from './index';
import {
	coreOf,
	mount as mountLimited,
	notices,
	p,
	select,
	viewOf,
	setUpLimitedEditors,
} from './__fixtures__/limited-editor';

setUpLimitedEditors();

const mount = (blocks: unknown[], rest: Partial<DocumentModel> = {}, limited = false) =>
	mountLimited(blocks as never, rest, limited);
const button = (editor: DocxEditorElement) =>
	editor.shadowRoot!.querySelector<HTMLButtonElement>(
		'.dve-ribbon [aria-label="Text effects and typography"]',
	)!;
const dialog = (editor: DocxEditorElement) =>
	editor.shadowRoot!.querySelector<HTMLElement & { open: boolean }>('.dve-effects-dialog')!;
const field = (editor: DocxEditorElement, label: string) =>
	[...dialog(editor).querySelectorAll('label')]
		.find((item) => item.textContent?.startsWith(label))!
		.querySelector('select')!;
async function open(editor: DocxEditorElement) {
	button(editor).click();
	await vi.waitFor(() => expect(dialog(editor)?.open).toBe(true));
}
function choose(editor: DocxEditorElement, label: string, value: string) {
	const select = field(editor, label);
	select.value = value;
	select.dispatchEvent(new Event('change', { bubbles: true }));
}
const click = (editor: DocxEditorElement, label: string) =>
	[...dialog(editor).querySelectorAll('button')].find((b) => b.textContent === label)!.click();
const runs = (editor: DocxEditorElement, block = 0) =>
	(editor.documentModel!.blocks[block] as Paragraph).runs;

describe('Home > Text Effects and Typography', () => {
	it('applies a preset and typography in one undo step, saves it and reloads it', async () => {
		const editor = mount([p('a', [{ text: 'Price 1234', bold: true }])]);
		select(viewOf(editor), 1, 11);
		await open(editor);
		click(editor, 'Shadow');
		choose(editor, 'Number form', 'oldStyle');
		choose(editor, 'Stylistic set', '3');
		click(editor, 'OK');
		expect(runs(editor)[0]).toMatchObject({
			bold: true,
			textShadow: { dist: 38100 },
			numForm: 'oldStyle',
			stylisticSets: [{ id: 3, on: true }],
		});
		const bytes = await editor.saveBytes();
		const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
		expect(xml).toMatch(/<w14:shadow [^>]*>[\s\S]*<w14:numForm /);
		expect(xml).toMatch(/mc:Ignorable="[^"]*w14/);
		const reopened = (await loadDocx(bytes)).model.blocks[0] as Paragraph;
		expect(reopened.runs[0]).toMatchObject({ numForm: 'oldStyle', textShadow: { dist: 38100 } });
		undo(viewOf(editor).state, viewOf(editor).dispatch);
		expect(runs(editor)[0]).toMatchObject({ text: 'Price 1234', bold: true });
		expect(runs(editor)[0]!.textShadow).toBeUndefined();
		expect(runs(editor)[0]!.numForm).toBeUndefined();
	});

	it('draws what it can on the editing surface', async () => {
		const editor = mount([p('a', [{ text: 'Glow 12' }])]);
		select(viewOf(editor), 1, 7);
		await open(editor);
		choose(editor, 'Glow', '8');
		choose(editor, 'Outline', '0.75');
		choose(editor, 'Number spacing', 'tabular');
		choose(editor, 'Stylistic set', '2');
		click(editor, 'OK');
		const style = viewOf(editor).dom.querySelector('[style*="text-shadow"]')?.getAttribute('style');
		expect(style).toContain('text-shadow');
		expect(style).toContain('-webkit-text-stroke');
		expect(style).toContain('tabular-nums');
		expect(style).toContain('"ss02"');
	});

	it('shows a mixed selection as mixed and changes only what was touched', async () => {
		const editor = mount([
			p('a', [
				{ text: 'one ', textGlow: { rad: 101600 }, numForm: 'lining' },
				{ text: 'two', textShadow: { blurRad: 1, dist: 2, dir: 3 }, numForm: 'oldStyle' },
			]),
		]);
		select(viewOf(editor), 1, 8);
		await open(editor);
		expect(field(editor, 'Number form').selectedIndex).toBe(-1);
		expect(field(editor, 'Glow').selectedIndex).toBe(-1);
		choose(editor, 'Number form', 'lining');
		click(editor, 'OK');
		expect(runs(editor).map((run) => run.numForm)).toEqual(['lining', 'lining']);
		expect(runs(editor).map((run) => run.textGlow?.rad ?? run.textShadow?.dist)).toEqual([
			101600, 2,
		]);
	});

	it('keeps a gradient outline and 3-D it cannot show when other effects change', async () => {
		const zip = new JSZip();
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body><w:p><w:r><w:rPr><w14:textOutline w14:w="9525"><w14:gradFill/></w14:textOutline><w14:props3d w14:extrusionH="1"/></w:rPr><w:t>Keep</w:t></w:r></w:p><w:sectPr/></w:body></w:document>`,
		);
		const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const editor = mount(model.blocks);
		select(viewOf(editor), 1, 5);
		await open(editor);
		expect(field(editor, 'Outline').selectedIndex).toBe(-1);
		choose(editor, 'Glow', '5');
		click(editor, 'OK');
		const xml = await (
			await JSZip.loadAsync(await editor.saveBytes())
		)
			.file('word/document.xml')!
			.async('string');
		expect(xml).toContain('<w14:gradFill');
		expect(xml).toContain('w14:props3d');
		expect(xml).toContain('<w14:glow');
	});

	it('uses the stored marks at a caret for what is typed next', async () => {
		const editor = mount([p('a', [{ text: 'ab' }])]);
		select(viewOf(editor), 2);
		await open(editor);
		choose(editor, 'Glow', '11');
		click(editor, 'OK');
		expect(runs(editor)[0]!.textGlow).toBeUndefined();
		viewOf(editor).dispatch(viewOf(editor).state.tr.insertText('X'));
		expect(runs(editor).find((run) => run.text.includes('X'))?.textGlow).toMatchObject({
			rad: 139700,
		});
	});

	it('works inside a table cell', async () => {
		const editor = mount([
			{
				type: 'table',
				id: 't',
				rows: [[{ paragraphs: [{ type: 'paragraph', id: 'c', runs: [{ text: 'cell' }] }] }]],
			},
		]);
		let at = 0;
		viewOf(editor).state.doc.descendants((node, pos) => {
			if (node.isText && !at) at = pos;
		});
		viewOf(editor).dispatch(
			viewOf(editor).state.tr.setSelection(
				TextSelection.create(viewOf(editor).state.doc, at, at + 4),
			),
		);
		await open(editor);
		choose(editor, 'Reflection', '55');
		click(editor, 'OK');
		const cell = (
			editor.documentModel!.blocks[0] as unknown as {
				rows: { paragraphs: Paragraph[] }[][];
			}
		).rows[0]![0]!;
		expect(cell.paragraphs[0]!.runs[0]!.textReflection?.endPos).toBe(55000);
	});

	it('records the change as a formatting revision while changes are tracked', async () => {
		const editor = mount([p('a', [{ text: 'tracked' }])], { trackChanges: true });
		select(viewOf(editor), 1, 8);
		await open(editor);
		choose(editor, 'Glow', '5');
		click(editor, 'OK');
		const xml = await (
			await JSZip.loadAsync(await editor.saveBytes())
		)
			.file('word/document.xml')!
			.async('string');
		expect(xml).toContain('<w:rPrChange');
		expect(xml).toContain('<w14:glow');
	});

	it('is disabled and refused under formatting protection', async () => {
		const editor = mount([p('a', [{ text: 'locked' }])], {}, true);
		expect(button(editor).disabled).toBe(true);
		select(viewOf(editor), 1, 7);
		coreOf(editor).formatDialogs.open('textEffects');
		await vi.waitFor(() => expect(notices(editor)).toHaveLength(1));
		expect(dialog(editor)?.open ?? false).toBe(false);
	});

	it('has labelled controls and presets that report whether they are applied', async () => {
		const editor = mount([p('a', [{ text: 'abc' }])]);
		select(viewOf(editor), 1, 4);
		await open(editor);
		for (const control of dialog(editor).querySelectorAll('select'))
			expect(control.closest('label')?.textContent?.trim(), control.outerHTML).toBeTruthy();
		const presets = [...dialog(editor).querySelectorAll<HTMLButtonElement>('[data-preset]')];
		expect(presets.length).toBeGreaterThan(5);
		click(editor, 'Glow');
		expect(presets.filter((b) => b.getAttribute('aria-pressed') === 'true')).toHaveLength(1);
	});

	it('keeps the dash, join, cap and colour of an outline whose width changes', async () => {
		const line = (width: number) =>
			`<w14:textOutline w14:w="${width}" w14:cap="sq" w14:cmpd="dbl" w14:algn="in"><w14:solidFill><w14:schemeClr w14:val="accent2"><w14:satMod w14:val="175000"/><w14:alpha w14:val="20000"/></w14:schemeClr></w14:solidFill><w14:prstDash w14:val="sysDot"/><w14:miter w14:lim="800000"/></w14:textOutline>`;
		const zip = new JSZip();
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body><w:p><w:r><w:rPr>${line(9525)}</w:rPr><w:t>Line</w:t></w:r></w:p><w:sectPr/></w:body></w:document>`,
		);
		const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const editor = mount(model.blocks);
		select(viewOf(editor), 1, 5);
		await open(editor);
		choose(editor, 'Outline', '1.5');
		click(editor, 'OK');
		const saved = await JSZip.loadAsync(await editor.saveBytes());
		const xml = await saved.file('word/document.xml')!.async('string');
		expect(xml).toContain('mc:Ignorable="w14"');
		expect(xml.replaceAll(/ xmlns:w14="[^"]*"/g, '')).toContain(line(19050));
	});

	it('turns off an effect that comes from a style, and only then writes that it is off', async () => {
		const style = { textShadow: { blurRad: 1, dist: 38100, dir: 0 } };
		const styles = {
			characterStyles: {
				docDefaults: {},
				styles: { Fx: { id: 'Fx', name: 'Fx', type: 'character', formatting: style } },
			},
		} as unknown as Partial<DocumentModel>;
		const glow = { rad: 101600, color: { scheme: 'accent1' } };
		for (const pick of ['None', 'Clear text effects']) {
			const editor = mount([p('a', [{ text: 'styled', style: 'Fx', textGlow: glow }])], styles);
			select(viewOf(editor), 1, 7);
			await open(editor);
			expect(field(editor, 'Shadow').value).toBe('3');
			if (pick === 'None') {
				choose(editor, 'Shadow', 'none');
				choose(editor, 'Glow', 'none');
			} else click(editor, pick);
			click(editor, 'OK');
			const run = runs(editor)[0]!;
			expect(run.textShadow, pick).toMatchObject({ none: true, dist: 0 });
			expect(run.textGlow, pick).toBeUndefined();
			await open(editor);
			expect(field(editor, 'Shadow').value).toBe('none');
			click(editor, 'Cancel');
		}
	});

	it('draws a theme colour in the colour the document theme gives it', async () => {
		const theme = {
			...{ name: 'T', colorSchemeName: 'T', fontSchemeName: 'T', colorMapping: {} },
			colors: { accent1: '#12ab34' },
			fonts: { major: { latin: 'Arial' }, minor: { latin: 'Arial' } },
		} as unknown as NonNullable<DocumentModel['theme']>;
		const textFill = { color: { scheme: 'accent1' } };
		const editor = mount([p('a', [{ text: 'themed', color: '#ff0000', textFill }])], { theme });
		const inner = [...viewOf(editor).dom.querySelectorAll<HTMLElement>('p span')].at(-1)!;
		expect(inner.style.color).toBe('rgb(18, 171, 52)');
	});

	const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
	it('keeps values of the own file that are not valid when its paragraph is edited', async () => {
		const effects =
			'<w14:glow w14:rad="63500"><w14:schemeClr w14:val="foo"><w14:alpha w14:val="-5"/></w14:schemeClr></w14:glow>' +
			'<w14:textFill><w14:solidFill><w14:schemeClr w14:val="foo"/></w14:solidFill></w14:textFill>';
		const zip = await JSZip.loadAsync(await mount([p('a', [{ text: 'Effect' }])]).saveBytes());
		const source = await zip.file('word/document.xml')!.async('string');
		zip.file(
			'word/document.xml',
			source.replace(
				/<w:r>(?:<w:rPr>.*?<\/w:rPr>)?/,
				`<w:r><w:rPr xmlns:w14="${W14}">${effects}</w:rPr>`,
			),
		);
		const editor = mount([p('a', [{ text: 'x' }])]);
		await editor.load(await zip.generateAsync({ type: 'uint8array' }));
		const view = viewOf(editor);
		view.dispatch(view.state.tr.insertText('typed', 3));
		view.dispatch(view.state.tr.split(5));
		const saved = await JSZip.loadAsync(await editor.saveBytes());
		const xml = await saved.file('word/document.xml')!.async('string');
		expect(xml.replace(/ xmlns:\w+="[^"]*"/g, '').split(effects)).toHaveLength(3);
	});

	it('writes no colour name a co-author made up', async () => {
		const editor = mount([
			p('a', [
				{ text: 'x', textGlow: { rad: 5, color: { scheme: 'foo' } } },
				{ text: 'y', textGlow: { rad: 5, color: { scheme: 'accent1', alpha: -5 } } },
			]),
		]);
		const saved = await JSZip.loadAsync(await editor.saveBytes());
		const xml = await saved.file('word/document.xml')!.async('string');
		expect(xml).not.toContain('"foo"');
		expect(xml).toContain('<w14:alpha w14:val="0"/>');
	});

	it.each([{ ligatures: 5 }, { stylisticSets: 5 }, { textFill: 5 }])(
		'saves beside effects of a co-author that are none: %j',
		async (format) => {
			const editor = mount([p('a', [{ text: 'x' }, { text: '', break: 'page' }])], {
				footnotes: [{ id: '1', blocks: [{ type: 'paragraph', id: 'n', runs: [{ text: 'n' }] }] }],
			});
			const view = viewOf(editor);
			const notes = [
				{ id: '1', blocks: [{ type: 'paragraph', id: 'n', runs: [{ text: 'm', ...format }] }] },
			];
			view.dispatch(
				view.state.tr
					.setNodeAttribute(2, 'format', JSON.stringify(format))
					.setDocAttribute('noteParts', JSON.stringify({ footnotes: notes })),
			);
			const { model } = await loadDocx(await editor.saveBytes());
			expect((model.blocks[0] as Paragraph).runs.at(-1)).toMatchObject({ break: 'page' });
			expect((model.footnotes![0]!.blocks[0] as Paragraph).runs.at(-1)).toMatchObject({
				text: 'm',
			});
		},
	);
});
