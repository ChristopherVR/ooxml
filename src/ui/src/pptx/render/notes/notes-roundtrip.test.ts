// @vitest-environment jsdom
import JSZip from 'jszip';
import { PptxHandler } from 'ooxml-core/pptx';
import type { PptxSlide, PptxTextStyleLevels, TextSegment } from 'ooxml-core/pptx';
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest';

import { loadOnDemand } from '../../on-demand-loader';
import { definePptxNotesPage } from '../../web-components/notes-page';
import { updateSlideNotes } from '../editor-mutations';
import { keepNotesCaret } from './notes-caret';
import { applyParagraphCommand, readEditorSegments, resolveNotesSegments } from './notes-editor';
import { parseSegmentsFromRichEditor, seedNotesEditor } from './notes-html';
import { editPlainNotes } from './notes-utils';

definePptxNotesPage(customElements);

const NOTES = 'ppt/notesSlides/notesSlide1.xml';
const MASTER: PptxTextStyleLevels = {
	0: { fontSize: 16, color: '#112233', bold: true, fontFamily: 'Calibri' },
};
const RED =
	'<a:r><a:rPr lang="fr-FR" sz="1200"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:rPr><a:t>Red</a:t></a:r>';
const SUPER = '<a:r><a:rPr lang="de-DE" baseline="30000"/><a:t>up</a:t></a:r>';
const FIELD =
	'<a:fld type="slidenum" id="{0F9B84EA-7D68-4D60-9CB1-D50884785D1C}"><a:rPr lang="en-US"/><a:t>1</a:t></a:fld>';
const BULLET =
	'<a:pPr marL="171450" indent="-171450"><a:spcBef><a:spcPts val="600"/></a:spcBef><a:buChar char="•"/></a:pPr>';
const BOLD = '<a:r><a:rPr lang="en-US" b="1"/><a:t>Bold</a:t></a:r>';
const PLAIN = '<a:r><a:rPr lang="en-US"/><a:t> plain</a:t></a:r>';
const BODY = `<a:p>${RED}${SUPER}${FIELD}</a:p><a:p>${BULLET}${BOLD}${PLAIN}</a:p>`;

async function load(body = BODY) {
	const { handler: builder, createSlide } = await PptxHandler.createBlank();
	const blank = createSlide('Blank').build();
	const bytes = await builder.save(updateSlideNotes([blank], 0, 'placeholder text'));
	const zip = await JSZip.loadAsync(bytes);
	const xml = await zip.file(NOTES)!.async('string');
	zip.file(
		NOTES,
		xml.replace(/<a:p>(?:(?!<\/a:p>).)*placeholder text.*?<\/a:p>/su, () => body),
	);
	const handler = new PptxHandler();
	const deck = await handler.load(await zip.generateAsync({ type: 'arraybuffer' }));
	return { handler, slide: deck.slides[0]! };
}

async function save(handler: PptxHandler, slide: PptxSlide, notes: string, runs: TextSegment[]) {
	const zip = await JSZip.loadAsync(await handler.save(updateSlideNotes([slide], 0, notes, runs)));
	const xml = await zip.file(NOTES)!.async('string');
	const text = /type="body".*?<p:txBody>.*?(?<text><a:p>.*)<\/p:txBody>/su.exec(xml)?.groups?.text;
	return (text ?? '').replace(/<(?<tag>a:\w+)(?<rest>[^<>]*)><\/\k<tag>>/gu, '<$<tag>$<rest>/>');
}

beforeAll(async () => void (await loadOnDemand()), 120_000);

/** The text node of the editor that spells `text`. */
function textNode(editor: Node, text: string): Text {
	const walker = editor.ownerDocument!.createTreeWalker(editor, NodeFilter.SHOW_TEXT);
	while (walker.nextNode()) {
		if (walker.currentNode.textContent === text) return walker.currentNode as Text;
	}
	throw new Error(`No text ${text}`);
}

/** Split the paragraph after `node`, the way browsers do on Enter: a copy of its block and run. */
function pressEnter(node: Text, typed: string) {
	const run = node.parentElement!;
	const block = run.closest('div')!;
	const next = block.cloneNode(false) as HTMLElement;
	const copy = run.cloneNode(false) as HTMLElement;
	copy.append(typed || '');
	if (!typed) copy.append(node.ownerDocument.createElement('br'));
	next.append(copy);
	while (run.nextSibling) next.append(run.nextSibling);
	block.after(next);
}

type Surface = (
	slide: PptxSlide,
	type: (editor: HTMLElement) => void,
) => { notes: string; segments: TextSegment[] };

/** The Notes panel of every binding: the shared helpers, seeded with the notes master's style. */
const panel: Surface = (slide, type) => {
	const editor = document.createElement('div');
	document.body.append(editor);
	seedNotesEditor(editor, resolveNotesSegments(slide), MASTER);
	type(editor);
	const { segments, text } = readEditorSegments(editor);
	return { notes: text, segments };
};

const page: Surface = (slide, type) => {
	const view = document.createElement('pptx-ui-notes-page');
	view.state = {
		slides: [slide],
		slideIndex: 0,
		canvasSize: { width: 960, height: 540 },
		notesSize: { width: 720, height: 960 },
		notesMaster: { path: '', notesStyle: MASTER } as never,
		canEdit: true,
	};
	let change: { notes: string; segments: TextSegment[] } | undefined;
	view.addEventListener('notes-page-change', (event) => (change = (event as CustomEvent).detail));
	document.body.append(view);
	const editor = view.shadowRoot!.querySelector<HTMLElement>('.notes')!;
	type(editor);
	editor.dispatchEvent(new Event('input', { bubbles: true }));
	view.remove();
	return change!;
};

afterEach(() => {
	document.body.replaceChildren();
	vi.useRealTimers();
});

describe.each([
	['Notes panel', panel],
	['Notes Page', page],
])('%s: one edit keeps the rest of the notes', (_name, surface) => {
	it('writes back every run, field and paragraph that was not edited', async () => {
		const { handler, slide } = await load();
		const { notes, segments } = surface(slide, (editor) => {
			textNode(editor, ' plain').data = ' plain!';
		});
		expect(notes).toBe('Redup1\nBold plain!');
		expect(await save(handler, slide, notes, segments)).toBe(BODY.replace(' plain', ' plain!'));
	});

	it('keeps bold and the bullet when Enter splits a paragraph', async () => {
		const { handler, slide } = await load();
		const { notes, segments } = surface(slide, (editor) =>
			pressEnter(textNode(editor, 'Bold'), 'Next'),
		);
		expect(notes).toBe('Redup1\nBold\nNext plain');
		expect(await save(handler, slide, notes, segments)).toBe(
			`<a:p>${RED}${SUPER}${FIELD}</a:p><a:p>${BULLET}${BOLD}</a:p>` +
				`<a:p>${BULLET}${BOLD.replace('Bold', 'Next')}${PLAIN}</a:p>`,
		);
	});

	it('keeps an empty paragraph as one paragraph', () => {
		const slide = { id: 's', rId: '', slideNumber: 1, elements: [], notes: 'One\n\nTwo' };
		// Notes nobody typed in are not reported.
		const { notes } = surface(slide, (editor) => {
			textNode(editor, 'Two').data = 'Two!';
		});
		expect(notes).toBe('One\n\nTwo!');
	});

	it('changes only what a formatting command changed', async () => {
		const { handler, slide } = await load();
		const { notes, segments } = surface(slide, (editor) => {
			const run = textNode(editor, 'Red');
			const italic = document.createElement('i');
			run.replaceWith(italic);
			italic.append(run);
			textNode(editor, 'Bold').parentElement!.style.fontWeight = 'normal';
		});
		expect(await save(handler, slide, notes, segments)).toBe(
			BODY.replace('sz="1200"', 'sz="1200" i="1"').replace('b="1"', 'b="0"'),
		);
	});

	it('never saves a CSS colour or a size in points as pixels', async () => {
		const { handler, slide } = await load();
		const { notes, segments } = surface(slide, (editor) => {
			editor.lastElementChild!.insertAdjacentHTML(
				'beforeend',
				'<span style="color: rgb(0, 128, 0); font-size: 12pt">pasted</span>',
			);
		});
		const saved = await save(handler, slide, notes, segments);
		expect(saved).toContain('sz="1200"');
		expect(saved).toContain('<a:srgbClr val="008000"/>');
		expect(saved).not.toMatch(/rgb\(|112233/u);
	});

	it('saves plain notes without the look of the notes master', async () => {
		const { handler, slide } = await load(
			'<a:p><a:r><a:rPr lang="en-US"/><a:t>Text</a:t></a:r></a:p>',
		);
		const { notes, segments } = surface(slide, (editor) => {
			textNode(editor, 'Text').data = 'Text.';
		});
		expect(await save(handler, slide, notes, segments)).toBe(
			'<a:p><a:r><a:rPr lang="en-US"/><a:t>Text.</a:t></a:r></a:p>',
		);
	});
});

describe('Notes panel commands', () => {
	it('turns a bullet off, on and into an indent without losing the paragraph', async () => {
		const { handler, slide } = await load();
		const editor = document.createElement('div');
		document.body.append(editor);
		seedNotesEditor(editor, resolveNotesSegments(slide), MASTER);
		document.getSelection()!.setPosition(textNode(editor, ' plain'), 2);
		const off = applyParagraphCommand(editor, readEditorSegments(editor).segments, 'bullet');
		expect(off.text).toBe('Redup1\nBold plain');
		const saved = await save(handler, slide, off.text, off.segments);
		expect(saved).toBe(BODY.replace('<a:buChar char="•"/>', '<a:buNone/>'));
		seedNotesEditor(editor, off.segments, MASTER);
		document.getSelection()!.setPosition(textNode(editor, 'Bold'), 1);
		const on = applyParagraphCommand(editor, off.segments, 'bullet');
		seedNotesEditor(editor, on.segments, MASTER);
		expect(readEditorSegments(editor).text).toBe('Redup1\nBold plain');
		document.getSelection()!.setPosition(textNode(editor, 'Red'), 1);
		const indented = applyParagraphCommand(editor, on.segments, 'indent');
		expect(await save(handler, slide, indented.text, indented.segments)).toContain(
			`<a:p><a:pPr marL="228600"/>${RED}`,
		);
	});

	it('keeps formatting when the notes are edited as plain text', async () => {
		const { handler, slide } = await load();
		const segments = editPlainNotes(resolveNotesSegments(slide), 'Redup1\nBold plainer');
		expect(await save(handler, slide, 'Redup1\nBold plainer', segments)).toBe(
			BODY.replace(' plain', ' plainer'),
		);
	});
});

describe('Notes Page typing', () => {
	it('leaves the editor alone when its own notes come back with a loaded notes style', async () => {
		vi.useFakeTimers();
		const view = document.createElement('pptx-ui-notes-page');
		view.addEventListener('notes-page-change', (event) => {
			const { slideIndex, notes, segments } = (event as CustomEvent).detail;
			view.state = {
				...view.state!,
				slides: updateSlideNotes(view.state!.slides, slideIndex, notes, segments),
			};
		});
		view.state = {
			slides: [{ id: 's', rId: '', slideNumber: 1, elements: [], notes: 'First' }],
			slideIndex: 0,
			canvasSize: { width: 960, height: 540 },
			notesSize: { width: 720, height: 960 },
			notesMaster: { path: '', notesStyle: MASTER } as never,
			canEdit: true,
		};
		document.body.append(view);
		const editor = view.shadowRoot!.querySelector<HTMLElement>('.notes')!;
		const node = textNode(editor, 'First');
		node.data = 'First!';
		editor.dispatchEvent(new Event('input', { bubbles: true }));
		vi.runAllTimers();
		await view.updateComplete;
		expect(view.state!.slides[0]!.notes).toBe('First!');
		expect(node.isConnected).toBe(true);
	});
});

describe('an equation in the notes', () => {
	const equation = (): TextSegment => ({
		text: '[Equation]',
		style: {},
		equationXml: { 'm:oMath': {} },
		equationSourceXml: { 'a14:m': { 'm:oMath': {} } },
	});

	it('is one locked piece that the rich editor reads back whole', () => {
		const editor = document.createElement('div');
		seedNotesEditor(editor, [{ text: 'If ', style: {} }, equation()]);
		expect(editor.querySelector('[contenteditable="false"]')?.textContent).toBe('[Equation]');
		expect(parseSegmentsFromRichEditor(editor)[1]).toMatchObject(equation());
	});

	const run = (text: string) => ({ 'm:r': { 'm:t': text } });
	const fraction = (): TextSegment => ({
		...equation(),
		equationXml: { 'm:oMath': { 'm:f': { 'm:num': run('a'), 'm:den': run('b') } } },
	});

	it('shows its maths, and reads back as the same equation', () => {
		const editor = document.createElement('div');
		const segments = [{ text: 'If ', style: {} }, fraction(), { text: ' then', style: {} }];
		seedNotesEditor(editor, segments);
		const shown = editor.querySelector('[contenteditable="false"]')!;
		expect(shown.querySelector('mfrac')).not.toBeNull();
		expect(shown.textContent).toBe('ab');
		expect(parseSegmentsFromRichEditor(editor)).toMatchObject(segments);
		shown.after('!');
		const typed = parseSegmentsFromRichEditor(editor);
		expect(typed.map(({ text }) => text)).toEqual(['If ', '[Equation]', '!', ' then']);
		expect(typed[1]!.equationXml).toEqual(fraction().equationXml);
	});

	it('stays an equation when it is made bold, copied or stands next to its copy', () => {
		const editor = document.createElement('div');
		seedNotesEditor(editor, [fraction()]);
		const shown = editor.querySelector<HTMLElement>('[data-equation]')!;
		shown.after(shown.cloneNode(true));
		const bold = document.createElement('b');
		shown.replaceWith(bold);
		bold.append(shown);
		const read = parseSegmentsFromRichEditor(editor);
		expect(read.map(({ equationXml, style }) => [Boolean(equationXml), style.bold])).toEqual([
			[true, true],
			[true, undefined],
		]);
	});

	it('is still the equation when it is pasted into the notes of another slide', () => {
		const from = document.createElement('div');
		seedNotesEditor(from, [
			{ text: 'If ', style: {} },
			{ ...fraction(), style: { hyperlink: 'https://example.com/', hyperlinkRId: 'rId7' } },
		]);
		const copied = from.querySelector('[data-equation]')!.outerHTML;
		const editor = document.createElement('div');
		seedNotesEditor(editor, [{ text: 'Then ', style: {} }]);
		editor.firstElementChild!.insertAdjacentHTML('beforeend', `<b>${copied}</b>`);
		const [text, pasted, ...rest] = parseSegmentsFromRichEditor(editor);
		expect(text!.text).toBe('Then ');
		expect(pasted).toMatchObject({
			text: '[Equation]',
			equationXml: fraction().equationXml,
			equationSourceXml: fraction().equationSourceXml,
			style: { bold: true, hyperlink: 'https://example.com/' },
		});
		// The relationship belongs to the notes it was copied from.
		expect(pasted!.style.hyperlinkRId).toBeUndefined();
		expect(rest).toEqual([]);
	});

	it('names no part of the file it was copied from', () => {
		const click = { '@_r:id': 'rId4', '@_action': 'ppaction://program' };
		const linked = {
			'm:oMath': { 'm:r': { 'a:rPr': { '@_i': '1', 'a:hlinkClick': click }, 'm:t': 'a' } },
		};
		const from = document.createElement('div');
		seedNotesEditor(from, [
			{ ...equation(), equationXml: linked, equationSourceXml: { 'a14:m': linked } },
		]);
		const editor = document.createElement('div');
		seedNotesEditor(editor, []);
		editor.innerHTML = from.innerHTML;
		const plain = { 'm:oMath': { 'm:r': { 'a:rPr': { '@_i': '1' }, 'm:t': 'a' } } };
		const [pasted] = parseSegmentsFromRichEditor(editor);
		expect(pasted!.equationXml).toEqual(plain);
		expect(pasted!.equationSourceXml).toEqual({ 'a14:m': plain });
		// Its own notes keep it as it was read.
		expect(parseSegmentsFromRichEditor(from)[0]!.equationXml).toEqual(linked);
	});

	it('becomes text when it comes from a page this editor does not know', () => {
		const editor = document.createElement('div');
		seedNotesEditor(editor, [fraction()]);
		const maths =
			'<math><semantics><mfrac><mi>a</mi><mrow><mn>2</mn><mo>\u2062</mo><mi>b</mi></mrow></mfrac>' +
			'<annotation encoding="application/x-tex">\\frac{a}{2b}</annotation></semantics></math>';
		// A name nobody gave, and one that says it is a run of these notes.
		editor.innerHTML = `<div>${maths} and <span data-equation data-run="1-2:0" contenteditable="false">${maths}</span></div>`;
		const read = parseSegmentsFromRichEditor(editor);
		expect(read.map(({ text }) => text).join('')).toBe('a 2 b and a 2 b');
		expect(read.some(({ equationXml }) => equationXml)).toBe(false);
	});

	const squared =
		'<math><semantics><mrow><mi>E</mi><mo>=</mo><mi>m</mi><msup><mi>c</mi><mn>2</mn></msup></mrow>' +
		'<annotation encoding="application/x-tex">E=mc^2</annotation></semantics></math>';
	const drawn = '<span>E</span><span>=</span><span>mc<span>2</span></span>';
	const readHtml = (html: string) => {
		const editor = document.createElement('div');
		seedNotesEditor(editor, []);
		editor.innerHTML = html;
		return parseSegmentsFromRichEditor(editor)
			.map(({ text }) => text)
			.join('');
	};

	it.each([
		[
			'KaTeX',
			`<span class="katex"><span class="katex-mathml">${squared}</span><span class="katex-html" aria-hidden="true">${drawn}</span></span>`,
		],
		[
			'MathJax 2',
			`<span class="MathJax" role="presentation"><nobr aria-hidden="true">${drawn}</nobr><span class="MJX_Assistive_MathML" role="presentation">${squared}</span></span>`,
		],
		[
			'MathJax 3',
			`<mjx-container class="MathJax"><mjx-math aria-hidden="true">${drawn}</mjx-math> <mjx-assistive-mml>${squared}</mjx-assistive-mml></mjx-container>`,
		],
	])('is pasted once from a page that also draws it: %s', (_, formula) => {
		expect(readHtml(`<div>So ${formula} holds</div>`)).toBe('So E = m c 2 holds');
	});

	it('has no space of the page between a formula and its drawing', () => {
		const maths = `<span>${squared}</span>`;
		const drawing = `<span aria-hidden="true">${drawn}</span>`;
		for (const [first, last] of [
			[maths, drawing],
			[drawing, maths],
		]) {
			expect(readHtml(`<div>So <span>${first}\n${last}</span> holds</div>`)).toBe(
				'So E = m c 2 holds',
			);
			// These spaces are what parts the formula from the words, and one formula from the next.
			expect(readHtml(`<div>So<span> ${first}${last} </span>holds</div>`)).toBe(
				'So E = m c 2 holds',
			);
			expect(readHtml(`<div><span>${first}${last} ${first}${last}</span></div>`)).toBe(
				'E = m c 2 E = m c 2',
			);
		}
	});

	it('leaves text that is hidden from a screen reader but draws no maths', () => {
		const star = '<span aria-hidden="true">\u2605</span>';
		expect(readHtml(`<div>${star}<math><mi>x</mi></math></div>`)).toBe('\u2605x');
		expect(readHtml(`<div><b>${star} so <math><mi>x</mi></math></b></div>`)).toBe('\u2605 so x');
		expect(readHtml(`<div><b>${star}</b></div>`)).toBe('\u2605');
	});

	it('keeps text that stands directly in the maths, or beside a space in it', () => {
		expect(readHtml('<div><math>x+1</math></div>')).toBe('x+1');
		expect(readHtml('<div><math><mtext>a<mspace></mspace>b</mtext></math></div>')).toBe('a b');
	});

	it('is forgotten after many others were shown, and then pasted as text', () => {
		const from = document.createElement('div');
		seedNotesEditor(from, [fraction()]);
		const copied = from.innerHTML;
		seedNotesEditor(document.createElement('div'), Array.from({ length: 64 }, fraction));
		const editor = document.createElement('div');
		seedNotesEditor(editor, []);
		editor.innerHTML = copied;
		expect(parseSegmentsFromRichEditor(editor)).toMatchObject([{ text: 'a b' }]);
	});

	it('cannot bring markup of its own, or stop the notes from opening', () => {
		const editor = document.createElement('div');
		const hostile = fraction();
		hostile.equationXml = { 'm:oMath': run('<img src=x onerror=alert(1)>') };
		let deep: Record<string, unknown> = run('x');
		for (let level = 0; level < 20_000; level++) {
			deep = { 'm:f': { 'm:num': deep, 'm:den': {} } };
		}
		seedNotesEditor(editor, [hostile, { ...equation(), equationXml: { 'm:oMath': deep } }]);
		expect(editor.querySelector('img, script, [onerror]')).toBeNull();
		expect(editor.textContent).toContain('[Equation]');
	});

	it('keeps the caret next to it, not inside, when the notes are filled again', () => {
		const editor = document.createElement('div');
		editor.contentEditable = 'true';
		editor.tabIndex = 0;
		document.body.append(editor);
		const segments = [{ text: 'If ', style: {} }, fraction()];
		seedNotesEditor(editor, segments);
		editor.focus();
		const line = editor.firstElementChild!;
		getSelection()!.collapse(line, line.childNodes.length);
		keepNotesCaret(editor, () => seedNotesEditor(editor, segments));
		const { anchorNode, anchorOffset } = getSelection()!;
		expect(anchorNode).toBe(editor.firstElementChild);
		expect(anchorOffset).toBe(2);
		getSelection()!.removeAllRanges();
		editor.remove();
	});

	it('does not swallow text typed next to it in the plain editor', () => {
		const segments = [{ text: 'If ', style: {} }, equation()];
		const typed = editPlainNotes(segments, 'If [Equation] then');
		expect(typed.map(({ text, equationXml }) => [text, Boolean(equationXml)])).toEqual([
			['If ', false],
			['[Equation]', true],
			[' then', false],
		]);
		const broken = editPlainNotes(segments, 'If [Equat]');
		expect(broken.some(({ equationXml }) => equationXml)).toBe(false);
		// What is left of the stand-in is not text of the notes.
		expect(broken.map(({ text }) => text).join('')).toBe('If ');
	});
});
