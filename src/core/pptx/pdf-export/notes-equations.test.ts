import { expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { PresentationBuilder } from '../core/builders/sdk/PresentationBuilder';
import type { TextSegment } from '../core/types';
import { exportPptxPdf } from './index';

const run = (text: string) => ({ 'm:r': { 'm:t': text } });
const equation = (tree: Record<string, unknown>): TextSegment => ({
	text: '[Equation]',
	style: {},
	equationXml: { 'm:oMath': tree },
});

async function notesPage(notesSegments: TextSegment[]) {
	const { data, createSlide } = await PresentationBuilder.create({ initialSlideCount: 0 });
	const slide = createSlide('Blank').build();
	slide.notesSegments = notesSegments;
	slide.notes = notesSegments.map(({ text }) => text).join('');
	data.slides.push(slide);
	const { bytes } = await exportPptxPdf(data, { layout: 'notes' });
	const { spans } = await (await openPdf(bytes)).page(0);
	return (text: string) => spans.find((span) => span.text.includes(text));
}

it('draws an equation in the notes in its line, and moves the next line below it', async () => {
	const lines = (middle: TextSegment): TextSegment[] => [
		{ text: 'If ', style: {} },
		middle,
		{ text: ' then', style: {} },
		{ text: '\n', style: {}, isParagraphBreak: true },
		{ text: 'Second', style: {} },
	];
	const drawn = await notesPage(
		lines(equation({ 'm:f': { 'm:num': run('n'), 'm:den': run('d') } })),
	);
	expect(drawn('[Equation]')).toBeUndefined();
	const before = drawn('If')!;
	const numerator = drawn('n')!;
	const after = drawn('then')!;
	expect(numerator.x).toBeGreaterThan(before.x);
	expect(after.x).toBeGreaterThan(numerator.x);
	expect(after.y).toBeCloseTo(before.y, 1);
	const plain = await notesPage(lines({ text: 'n', style: {} }));
	const gap = (find: typeof drawn) => Math.abs(find('Second')!.y - find('If')!.y);
	expect(gap(drawn)).toBeGreaterThan(gap(plain));
});

it('keeps the stand-in text of an equation it cannot draw', async () => {
	const find = await notesPage([equation({}), { text: ' stays', style: {} }]);
	expect(find('[Equation]')).toBeDefined();
});
