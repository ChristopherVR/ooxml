// @vitest-environment jsdom
// Home > Phonetic Guide in the mounted editor with its full set of plugins.
import JSZip from 'jszip';
import { loadDocx, type DocumentModel, type Paragraph } from 'ooxml-core/docx';
import { createRubyGuide } from 'ooxml-core/docx';
import { permissionRanges } from 'ooxml-core/docx/ui';
import { redo, undo } from 'prosemirror-history';
import { NodeSelection, TextSelection } from 'prosemirror-state';
import { describe, expect, it, vi } from 'vitest';
import { addBookmark, bookmarkRanges } from './bookmark-commands';
import { addComment } from './comment-commands';
import type { DocxEditorElement } from './index';
import {
	coreOf,
	LIMITED,
	mount as mountLimited,
	notices,
	p,
	select,
	viewOf,
	setUpLimitedEditors,
} from './__fixtures__/limited-editor';

setUpLimitedEditors();

const mount = (blocks: Paragraph[] | DocumentModel['blocks'], rest: Partial<DocumentModel> = {}) =>
	mountLimited(blocks as never, rest, false);
const button = (editor: DocxEditorElement) =>
	editor.shadowRoot!.querySelector<HTMLButtonElement>('.dve-ribbon [aria-label="Phonetic guide"]')!;
const dialog = (editor: DocxEditorElement) =>
	editor.shadowRoot!.querySelector<HTMLElement & { open: boolean }>('.dve-phonetic-dialog')!;
const field = (editor: DocxEditorElement, label: string) =>
	dialog(editor).querySelector<HTMLInputElement | HTMLSelectElement>(`[aria-label="${label}"]`)!;
const readings = (editor: DocxEditorElement) => [
	...dialog(editor).querySelectorAll<HTMLInputElement>('input[aria-label^="Reading for"]'),
];
const status = (editor: DocxEditorElement) => dialog(editor).querySelector('[role="status"]')!;
async function open(editor: DocxEditorElement) {
	button(editor).click();
	await vi_waitFor(() => expect(dialog(editor)?.open).toBe(true));
}
async function vi_waitFor(check: () => void) {
	const { vi } = await import('vitest');
	await vi.waitFor(check);
}
function type(input: HTMLInputElement, value: string) {
	input.value = value;
	input.dispatchEvent(new Event('input', { bubbles: true }));
}
const click = (editor: DocxEditorElement, label: string) =>
	[...dialog(editor).querySelectorAll('button')].find((b) => b.textContent === label)!.click();
const model = (editor: DocxEditorElement) => editor.documentModel!;
const runs = (editor: DocxEditorElement, block = 0) =>
	(model(editor).blocks[block] as Paragraph).runs;
const rubies = (editor: DocxEditorElement) => runs(editor).filter((run) => run.ruby);

describe('Home > Phonetic Guide', () => {
	it('adds a guide to each character, saves it and reloads it, in one undo step', async () => {
		const editor = mount([p('a', [{ text: '東京は', bold: true, fontSize: 14 }])] as never);
		select(viewOf(editor), 1, 4);
		await open(editor);
		expect(readings(editor).map((input) => input.getAttribute('aria-label'))).toEqual([
			'Reading for 東',
			'Reading for 京',
			'Reading for は',
		]);
		type(readings(editor)[0]!, 'とう');
		type(readings(editor)[1]!, 'きょう');
		click(editor, 'OK');
		expect(rubies(editor).map((run) => run.ruby!.annotation)).toEqual(['とう', 'きょう']);
		expect(rubies(editor)[0]!.ruby).toMatchObject({
			base: '東',
			baseSizePt: 14,
			alignment: 'center',
		});
		expect(runs(editor).map((run) => run.text)).toEqual(['', '', 'は']);
		expect(runs(editor)[2]).toMatchObject({ bold: true });
		const bytes = await editor.saveBytes();
		const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
		expect(xml).toMatch(/<w:ruby><w:rubyPr><w:rubyAlign w:val="center"\/><w:hps /);
		const reopened = (await loadDocx(bytes)).model.blocks[0] as Paragraph;
		expect(reopened.runs.filter((run) => run.ruby).map((run) => run.ruby!.annotation)).toEqual([
			'とう',
			'きょう',
		]);
		undo(viewOf(editor).state, viewOf(editor).dispatch);
		expect(runs(editor)).toMatchObject([{ text: '東京は', bold: true }]);
	});

	it('shows and sets a reading to the right of its base', async () => {
		const guide = createRubyGuide('學', 'ㄒㄩㄝˊ', { baseSizePt: 12, alignment: 'rightVertical' });
		const editor = mount([p('a', [{ text: '', ruby: guide }, { text: '好' }])] as never);
		select(viewOf(editor), 1, 3);
		await open(editor);
		const align = field(editor, 'Alignment') as HTMLSelectElement;
		expect(align.value).toBe('rightVertical');
		type(readings(editor)[1]!, 'ㄏㄠˇ');
		align.dispatchEvent(new Event('change'));
		click(editor, 'OK');
		expect(rubies(editor).map((run) => run.ruby!.alignment)).toEqual([
			'rightVertical',
			'rightVertical',
		]);
	});

	it('edits an existing guide: the reading, alignment, offset and size, keeping its other parts', async () => {
		const guide = createRubyGuide('東', 'とう', { baseSizePt: 12 }, { italic: true });
		const xml = guide.sourceXml.replace('</w:rubyPr>', '<w:dirty w:val="1"/></w:rubyPr>');
		const editor = mount([
			p('a', [{ text: 'x' }, { text: '', ruby: { ...guide, sourceXml: xml } }]),
		] as never);
		viewOf(editor).dispatch(
			viewOf(editor).state.tr.setSelection(NodeSelection.create(viewOf(editor).state.doc, 2)),
		);
		await open(editor);
		expect(readings(editor)[0]!.value).toBe('とう');
		expect((field(editor, 'Alignment') as HTMLSelectElement).value).toBe('center');
		type(readings(editor)[0]!, 'ひがし');
		const align = field(editor, 'Alignment') as HTMLSelectElement;
		align.value = 'left';
		align.dispatchEvent(new Event('change'));
		type(field(editor, 'Offset (points)') as HTMLInputElement, '20');
		click(editor, 'OK');
		const edited = rubies(editor)[0]!.ruby!;
		expect(edited).toMatchObject({
			annotation: 'ひがし',
			alignment: 'left',
			raisePt: 20,
			sizePt: 6,
		});
		expect(edited.sourceXml).toContain('w:dirty');
		expect(edited.sourceXml).toMatch(/<w:i\/>/);
	});

	it('takes a guide off and keeps the formatting of its base text', async () => {
		const guide = createRubyGuide('東京', 'とうきょう', { baseSizePt: 12 }, { bold: true });
		const editor = mount([
			p('a', [{ text: 'a' }, { text: '', ruby: guide, color: '#ff0000' }]),
		] as never);
		select(viewOf(editor), 1, 3);
		viewOf(editor).dispatch(
			viewOf(editor).state.tr.setSelection(NodeSelection.create(viewOf(editor).state.doc, 2)),
		);
		await open(editor);
		click(editor, 'Remove Guide');
		expect(rubies(editor)).toEqual([]);
		expect(runs(editor).map((run) => [run.text, run.bold, run.color])).toEqual([
			['a', undefined, undefined],
			['東京', true, '#ff0000'],
		]);
	});

	it('clears one reading to leave plain text and keeps the other guide', async () => {
		const editor = mount([p('a', [{ text: '東京' }])] as never);
		select(viewOf(editor), 1, 3);
		await open(editor);
		type(readings(editor)[0]!, 'とう');
		type(readings(editor)[1]!, 'きょう');
		click(editor, 'OK');
		viewOf(editor).dispatch(
			viewOf(editor).state.tr.setSelection(TextSelection.create(viewOf(editor).state.doc, 1, 3)),
		);
		await open(editor);
		readings(editor)[0]!.focus();
		click(editor, 'Clear Reading');
		click(editor, 'OK');
		expect(runs(editor).map((run) => run.ruby?.annotation ?? run.text)).toEqual(['東', 'きょう']);
	});

	it('says what is wrong with a selection and an input, and writes nothing', async () => {
		const editor = mount([p('a', [{ text: '東' }]), p('b', [{ text: '京' }])] as never);
		select(viewOf(editor), 1, 4);
		await open(editor);
		expect(status(editor).textContent).toBe(
			'Select text within one paragraph, or an existing guide.',
		);
		expect(
			(dialog(editor).querySelector('.dve-dialog-primary') as HTMLButtonElement).disabled,
		).toBe(true);
		click(editor, 'Cancel');
		select(viewOf(editor), 1, 2);
		await open(editor);
		type(readings(editor)[0]!, 'x'.repeat(100));
		type(field(editor, 'Size (points)') as HTMLInputElement, '2000');
		click(editor, 'OK');
		expect(status(editor).textContent).toContain('Offset 0 to 1638');
		expect(rubies(editor)).toEqual([]);
		expect(dialog(editor).open).toBe(true);
	});

	it('is disabled and refused under formatting protection', async () => {
		const editor = mountLimited([p('a', [{ text: '東京' }])], {}, true);
		expect(button(editor).disabled).toBe(true);
		select(viewOf(editor), 1, 3);
		coreOf(editor).formatDialogs.open('phoneticGuide');
		await vi.waitFor(() => expect(notices(editor)).toHaveLength(1));
		expect(dialog(editor)?.open ?? false).toBe(false);
		expect(LIMITED.formatting).toBe(true);
	});

	it('refuses to add a guide while changes are tracked, as it cannot record one', async () => {
		const editor = mount([p('a', [{ text: '東京' }])] as never, { trackChanges: true });
		select(viewOf(editor), 1, 2);
		await open(editor);
		expect(status(editor).textContent).toContain('not tracked yet');
		expect(
			(dialog(editor).querySelector('.dve-dialog-primary') as HTMLButtonElement).disabled,
		).toBe(true);
		expect(readings(editor)).toEqual([]);
		expect(runs(editor).map((run) => run.text)).toEqual(['東京']);
	});

	it('works inside a table cell', async () => {
		const editor = mount([
			{
				type: 'table',
				id: 't',
				rows: [[{ paragraphs: [{ type: 'paragraph', id: 'c', runs: [{ text: '漢字' }] }] }]],
			},
		] as never);
		let at = 0;
		viewOf(editor).state.doc.descendants((node, pos) => {
			if (node.isText && !at) at = pos;
		});
		select(viewOf(editor), at, at + 2);
		await open(editor);
		type(readings(editor)[0]!, 'かん');
		click(editor, 'OK');
		let found = 0;
		viewOf(editor).state.doc.descendants((node) => {
			if (node.type.name === 'ruby') found++;
		});
		expect(found).toBe(1);
	});

	it('leaves Enter and Escape to an IME that is composing', async () => {
		const editor = mount([p('a', [{ text: '東' }])] as never);
		select(viewOf(editor), 1, 2);
		await open(editor);
		const input = readings(editor)[0]!;
		input.focus();
		type(input, 'とう');
		const press = (init: KeyboardEventInit) =>
			input.dispatchEvent(
				new KeyboardEvent('keydown', { bubbles: true, composed: true, cancelable: true, ...init }),
			);
		press({ key: 'Enter', isComposing: true });
		press({ key: 'Enter', keyCode: 229 });
		press({ key: 'Escape', isComposing: true });
		expect(dialog(editor).open).toBe(true);
		expect(rubies(editor)).toEqual([]);
		press({ key: 'Enter' });
		expect(dialog(editor).open).toBe(false);
		expect(rubies(editor)[0]!.ruby!.annotation).toBe('とう');
	});

	it('follows the text when another author types before it or in another paragraph', async () => {
		const editor = mount([p('a', [{ text: 'one' }]), p('b', [{ text: 'x東京y' }])] as never);
		select(viewOf(editor), 7, 9);
		await open(editor);
		type(readings(editor)[0]!, 'とう');
		const view = viewOf(editor);
		view.dispatch(view.state.tr.insertText('remote ', 1));
		view.dispatch(view.state.tr.insertText('zz', 14));
		view.dispatch(view.state.tr.insertText('end', view.state.doc.content.size - 1));
		click(editor, 'OK');
		expect(runs(editor, 0).map((run) => run.text)).toEqual(['remote one']);
		const text = runs(editor, 1).map((run) => run.ruby?.base ?? run.text);
		expect(text.join('')).toBe('xzz東京yend');
		expect(runs(editor, 1).find((run) => run.ruby)!.ruby).toMatchObject({
			base: '東',
			annotation: 'とう',
		});
	});

	it('refuses with a message when the text itself changed, and writes nothing', async () => {
		const editor = mount([p('a', [{ text: '東京' }])] as never);
		select(viewOf(editor), 1, 3);
		await open(editor);
		type(readings(editor)[0]!, 'とう');
		viewOf(editor).dispatch(viewOf(editor).state.tr.insertText('!', 2));
		click(editor, 'OK');
		expect(status(editor).textContent).toContain('This text has changed');
		expect(dialog(editor).open).toBe(true);
		expect(runs(editor).map((run) => run.text)).toEqual(['東!京']);
	});

	it('keeps a gradient and 3-D on the base text, and sizes the reading as Word does', async () => {
		const zip = new JSZip();
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body><w:p><w:r><w:rPr><w:sz w:val="28"/><w14:textFill><w14:gradFill/></w14:textFill><w14:props3d w14:extrusionH="1"/></w:rPr><w:t>東</w:t></w:r></w:p><w:sectPr/></w:body></w:document>`,
		);
		const loaded = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const editor = mount(loaded.model.blocks as never);
		select(viewOf(editor), 1, 2);
		await open(editor);
		expect(field(editor, 'Offset (points)').value).toBe('13');
		expect(field(editor, 'Size (points)').value).toBe('7');
		type(readings(editor)[0]!, 'とう');
		click(editor, 'OK');
		const xml = rubies(editor)[0]!.ruby!.sourceXml;
		expect(xml).toMatch(/<w:rubyBase>.*gradFill.*props3d.*<\/w:rubyBase>/s);
		expect(xml).toMatch(/<w:rt><w:r><w:rPr><w:sz w:val="14"\/>/);
	});

	it.each(['x-none', 'es-ES_tradnl', ''])(
		'adds a guide to text whose language is %j, which a guide cannot state',
		async (language) => {
			const editor = mount([p('a', [{ text: '東京', eastAsiaLanguage: language }])] as never);
			select(viewOf(editor), 1, 2);
			await open(editor);
			type(readings(editor)[0]!, 'とう');
			click(editor, 'OK');
			expect(dialog(editor).open).toBe(false);
			expect(rubies(editor).map((run) => run.ruby!.annotation)).toEqual(['とう']);
		},
	);

	it('says so when the change fails, and stays open', async () => {
		const editor = mount([p('a', [{ text: '東京' }])] as never);
		select(viewOf(editor), 1, 2);
		await open(editor);
		type(readings(editor)[0]!, 'とう');
		vi.spyOn(viewOf(editor), 'dispatch').mockImplementation(() => {
			throw new Error('no');
		});
		click(editor, 'OK');
		expect(dialog(editor).open).toBe(true);
		expect(status(editor).textContent).toBe('The phonetic guides could not be changed.');
	});

	it('clears the reading that was edited last, also when the button takes the focus', async () => {
		const editor = mount([p('a', [{ text: '東京都' }])] as never);
		select(viewOf(editor), 1, 4);
		await open(editor);
		readings(editor).forEach((input, index) => type(input, `r${index}`));
		readings(editor)[1]!.focus();
		const clear = [...dialog(editor).querySelectorAll('button')].find(
			(item) => item.textContent === 'Clear Reading',
		)!;
		clear.focus();
		clear.click();
		expect(readings(editor).map((input) => input.value)).toEqual(['r0', '', 'r2']);
	});

	it('takes words and readings of 100 characters outside the basic plane', async () => {
		const editor = mount([p('a', [{ text: '😀'.repeat(101) }])] as never);
		select(viewOf(editor), 1, 203);
		await open(editor);
		expect(readings(editor)).toHaveLength(2);
		const [first] = readings(editor);
		expect(first!.maxLength).toBeGreaterThanOrEqual(200);
		type(first!, '😀'.repeat(101));
		click(editor, 'OK');
		expect(status(editor).textContent).toContain('up to 100 characters');
		type(first!, '😀'.repeat(100));
		click(editor, 'OK');
		expect(rubies(editor).map((run) => [...run.ruby!.base].length)).toEqual([100]);
		expect(rubies(editor)[0]!.ruby!.annotation).toBe('😀'.repeat(100));
	});

	it('keeps a character whole with its marks and variation selectors', async () => {
		const units = ['か\u3099', '葛\u{E0100}', '辻\uFE00', 'ｶ\uFF9E', 'ﾊ\uFF9F', 'e\u0301a'];
		const text = units.join('');
		// Longer than a guide can be: it stays text instead of losing marks.
		const editor = mount([p('a', [{ text: `${text}か${'\u3099'.repeat(100)}` }])] as never);
		select(viewOf(editor), 1, text.length + 102);
		await open(editor);
		expect(readings(editor).map((input) => input.getAttribute('aria-label'))).toEqual(
			units.map((unit) => `Reading for ${unit}`),
		);
		for (const input of readings(editor)) type(input, 'x');
		click(editor, 'OK');
		expect(rubies(editor).map((run) => run.ruby!.base)).toEqual(units);
		expect(
			runs(editor)
				.map((run) => run.text)
				.join(''),
		).toBe(`か${'\u3099'.repeat(100)}`);
		const reopened = (await loadDocx(await editor.saveBytes())).model.blocks[0] as Paragraph;
		expect(reopened.runs.flatMap((run) => run.ruby?.base ?? [])).toEqual(units);
	});

	it('keeps the bookmark, the comment and the editable range of exactly its text', async () => {
		const editor = mount([
			{
				...p('a', [{ text: 'ab 東京 cd' }]),
				permissions: [{ id: '7', group: 'everyone', from: 3, to: 5 }],
			},
			p('b', [{ text: 'Other' }]),
		] as never);
		const view = viewOf(editor);
		select(view, 10 + 1, 10 + 1);
		select(view, 4, 6);
		addBookmark(view, 'Tokyo');
		select(view, 5, 6);
		addBookmark(view, 'Kyo');
		select(view, 4, 6);
		addComment(view, 'Ada', 'note', () => 'c1');
		const { doc } = view.state;
		const other = doc.content.size - 6;
		select(view, other, other + 3);
		addBookmark(view, 'Other');
		const ranges = () => ({
			marks: Object.fromEntries(
				bookmarkRanges(view.state.doc).map(({ name, from, to }) => [name, [from, to]]),
			),
			permissions: permissionRanges(view.state.doc).map(({ from, to }) => [from, to]),
		});
		const commented = () => {
			let from = Infinity;
			let to = 0;
			view.state.doc.descendants((node, pos) => {
				if (!node.marks.some((mark) => mark.type.name === 'comment')) return;
				from = Math.min(from, pos);
				to = Math.max(to, pos + node.nodeSize);
			});
			return [from, to];
		};
		const markers = async () => {
			const zip = await JSZip.loadAsync(await editor.saveBytes());
			const xml = await zip.file('word/document.xml')!.async('string');
			return ['bookmarkStart', 'bookmarkEnd', 'commentRangeStart', 'commentRangeEnd'].map(
				(name) => xml.split(`<w:${name} `).length - 1,
			);
		};
		const check = async (kyo: [number, number]) => {
			const { marks, permissions } = ranges();
			expect(marks).toMatchObject({ Tokyo: [4, 6], Kyo: kyo });
			expect(view.state.doc.textBetween(...(marks.Other as [number, number]))).toBe('Oth');
			expect(permissions).toEqual([[4, 6]]);
			expect(commented()).toEqual([4, 6]);
			expect(await markers()).toEqual([3, 3, 1, 1]);
		};
		await check([5, 6]);
		const edit = async (change: () => void) => {
			select(view, 4, 6);
			await open(editor);
			change();
		};
		await edit(() => {
			type(readings(editor)[0]!, 'とう');
			type(readings(editor)[1]!, 'きょう');
			click(editor, 'OK');
		});
		expect(rubies(editor)).toHaveLength(2);
		await check([5, 6]);
		await edit(() => {
			const align = field(editor, 'Alignment') as HTMLSelectElement;
			align.value = 'left';
			align.dispatchEvent(new Event('change'));
			click(editor, 'OK');
		});
		expect(rubies(editor)[0]!.ruby!.alignment).toBe('left');
		await check([5, 6]);
		await edit(() => click(editor, 'Remove Guide'));
		expect(rubies(editor)).toHaveLength(0);
		await check([5, 6]);
		for (let step = 0; step < 3; step++) {
			undo(view.state, view.dispatch);
			await check([5, 6]);
		}
		for (let step = 0; step < 3; step++) {
			redo(view.state, view.dispatch);
			await check([5, 6]);
		}
	});
});
