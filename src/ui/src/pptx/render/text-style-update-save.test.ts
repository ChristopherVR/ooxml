import { hasTextProperties, PptxHandler } from 'ooxml-core/pptx';
import type { PptxElement, TextStyle } from 'ooxml-core/pptx';
import { expect, it } from 'vitest';

import { buildActionButtonElement } from './action-buttons';
import { newTextElement } from './editor-insert';
import { applyTextStyleUpdate } from './text-style-update';

async function savedRun(element: PptxElement): Promise<TextStyle> {
	const { handler, createSlide } = await PptxHandler.createBlank();
	const slide = createSlide('Blank').build();
	slide.elements.push({ ...element, id: 'made' } as PptxElement);
	const bytes = await handler.save([slide]);
	const { slides } = await new PptxHandler().load(bytes.slice().buffer as ArrayBuffer);
	const [made] = slides[0]!.elements;
	if (!made || !hasTextProperties(made)) throw new Error('No text was saved.');
	return made.textSegments![0]!.style;
}

it.each<Partial<TextStyle>>([
	{ bold: true },
	{ color: '#C00000' },
	{ fontSize: 40 },
	{ baseline: 30000 },
])('saves %o given to every selected character of a new text box', async (change) => {
	const text = 'Every word';
	const box = {
		...newTextElement(),
		text,
		textSegments: [{ text, style: { ...newTextElement().textStyle } }],
	} as PptxElement;
	const all = { startSegIdx: 0, startOffset: 0, endSegIdx: 0, endOffset: text.length };
	const { patch } = applyTextStyleUpdate(box, change, all);
	expect(await savedRun({ ...box, ...patch } as PptxElement)).toMatchObject(change);
});

it('saves the bold label of an action button', async () => {
	const button = buildActionButtonElement('actionButtonBeginning', 'b')!;
	expect(await savedRun(button)).toMatchObject({ bold: true });
});
