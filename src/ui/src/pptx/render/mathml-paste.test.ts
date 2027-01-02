// @vitest-environment jsdom
import { convertOmmlToLatex } from 'ooxml-core/math';
import { PptxHandler } from 'ooxml-core/pptx';
import type { PptxElement, TextPptxElement, TextSegment } from 'ooxml-core/pptx';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { readClipboardMath } from '../../files/clipboard-math';
import { clipboardTextBox } from './canvas-text-paste';
import { attachEditorImagePaste } from './editor-image-paste';
import { htmlToPasteSegments } from './html-text-paste';
import { attachInlineRichPaste } from './inline-rich-paste';

const size = { width: 960, height: 540 };
const SQUARE = '<math><msup><mi>x</mi><mn>2</mn></msup></math>';
/** As a page that typesets TeX has it: the maths, its source and the drawing. */
const typeset = (display = '') =>
	`<span class="tex"><span><math${display}><semantics><msup><mi>x</mi><mn>2</mn></msup>` +
	'<annotation encoding="application/x-tex">x^2</annotation></semantics></math></span>' +
	'<span aria-hidden="true"><span>x</span><span>2</span></span></span>';

const shown = (segments: readonly TextSegment[] | undefined) =>
	segments
		?.map(({ text, equationXml }) => (equationXml ? `<${convertOmmlToLatex(equationXml)}>` : text))
		.join('');

async function read(html: string, text = '') {
	return (await readClipboardMath(html, text))!;
}

const disposers: (() => void)[] = [];
afterEach(() => {
	for (const dispose of disposers.splice(0)) dispose();
	document.body.replaceChildren();
});

function paste(target: HTMLElement, data: Record<string, string>) {
	const event = new Event('paste', { bubbles: true, cancelable: true });
	Object.defineProperty(event, 'clipboardData', {
		value: { files: [], items: [], getData: (type: string) => data[type] ?? '' },
	});
	target.dispatchEvent(event);
	return event;
}

describe('MathML of a web page', () => {
	it('is an equation once, at its place in the text, with the look of that text', async () => {
		const { html, math } = await read(`<p style="color:#ff0000">where ${typeset()} is big.</p>`);
		const pasted = htmlToPasteSegments(
			html,
			{ fontSize: 18 },
			undefined,
			undefined,
			'inline',
			undefined,
			math,
		)!;
		expect(shown(pasted.segments)).toBe('where <x^{2}> is big.');
		const equation = pasted.segments.find(({ equationXml }) => equationXml)!;
		expect(equation.equationXml).toHaveProperty('m:oMath');
		expect(equation.style.color?.toLowerCase()).toBe('#ff0000');
		expect(pasted.rich).toBe(true);
	});

	it('is a display equation when the page shows it as one, alone in its paragraph', async () => {
		const { html, math } = await read(`<p>${typeset(' display="block"')}</p>`);
		const pasted = htmlToPasteSegments(html, {}, undefined, undefined, 'inline', undefined, math)!;
		expect(pasted.segments.find(({ equationXml }) => equationXml)?.equationXml).toHaveProperty(
			'm:oMathPara',
		);
	});

	it('is its text when it is over the limits', async () => {
		const wide = `<math><mtable><mtr>${'<mtd><mi>x</mi></mtd>'.repeat(65)}</mtr></mtable></math>`;
		const { html, math } = await read(`<p>a ${wide}</p>`);
		const pasted = htmlToPasteSegments(html, {}, undefined, undefined, 'inline', undefined, math)!;
		expect(pasted.segments.some(({ equationXml }) => equationXml)).toBe(false);
		expect(pasted.text).toMatch(/^a x x/u);
	});

	it('makes the box of Insert > Equation on the slide', async () => {
		const root = document.body.appendChild(document.createElement('div'));
		const canvas = root.appendChild(document.createElement('div'));
		const documentId = {};
		const insertTextBox = vi.fn<(element: TextPptxElement) => void>();
		disposers.push(
			attachEditorImagePaste(root, {
				getCanvas: () => canvas,
				getTarget: () => ({ documentId, slideId: 's1', canvasSize: size }),
				insertElement: vi.fn(),
				insertTextBox,
			}),
		);
		root.focus();
		const event = paste(root, { 'text/plain': SQUARE });
		expect(event.defaultPrevented).toBe(true);
		await vi.waitFor(() => expect(insertTextBox).toHaveBeenCalledOnce());
		const [box] = insertTextBox.mock.lastCall!;
		expect(shown(box.textSegments)).toBe('<x^{2}>');
		expect(box).toMatchObject({
			width: 400,
			height: 80,
			textStyle: { fontFamily: 'Cambria Math' },
		});
	});

	it('goes into the text being edited, and stays text with Keep Text Only', async () => {
		const root = document.body.appendChild(document.createElement('div'));
		const element = {
			id: 'tb1',
			type: 'text',
			text: 'Hello world',
			textSegments: [{ text: 'Hello world', style: {} }],
		} as unknown as PptxElement;
		const open = (): HTMLElement => {
			root.innerHTML = '<div data-inline-editor contenteditable="true">Hello world</div>';
			const editor = root.firstElementChild as HTMLElement;
			getSelection()!.collapse(editor.firstChild, 6);
			return editor;
		};
		const updateElement = vi.fn<(id: string, patch: Partial<TextPptxElement>) => void>();
		const enterEdit = vi.fn();
		disposers.push(
			attachInlineRichPaste(root, {
				getEditingElement: () => element,
				cancelEdit: () => root.replaceChildren(),
				updateElement: updateElement as never,
				enterEdit,
			}),
		);
		paste(open(), { 'text/html': `big ${SQUARE}`, 'text/plain': 'big x2' });
		await vi.waitFor(() => expect(updateElement).toHaveBeenCalledOnce());
		expect(shown(updateElement.mock.lastCall![1].textSegments)).toBe('Hello big <x^{2}>world');

		const editor = open();
		editor.dispatchEvent(
			new KeyboardEvent('keydown', { key: 'V', ctrlKey: true, shiftKey: true, bubbles: true }),
		);
		paste(editor, { 'text/html': SQUARE, 'text/plain': 'x2' });
		await Promise.resolve();
		expect(updateElement).toHaveBeenCalledOnce();
	});

	it('survives save and reload', async () => {
		const { html, text, math } = await read(`<p>where ${typeset()} is big.</p>`);
		const box = clipboardTextBox(html, text, size, false, math)!;
		const { handler, data, createSlide } = await PptxHandler.createBlank();
		const slide = createSlide('Blank').build();
		const bytes = await handler.save([{ ...slide, elements: [box] }]);
		expect(data).toBeDefined();
		const reloaded = new PptxHandler();
		const loaded = await reloaded.load(
			bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer,
		);
		const saved = loaded.slides[0]!.elements.find(
			(element) => 'textSegments' in element && element.textSegments?.length,
		) as TextPptxElement;
		expect(shown(saved.textSegments)).toBe('where <x^{2}> is big.');
		handler.dispose();
		reloaded.dispose();
	});
});
