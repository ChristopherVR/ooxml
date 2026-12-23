// @vitest-environment jsdom
import type { PptxSlide, TextSegment } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { buildNotesHtml, buildPrintHtmlDocument } from '../../export/print-document';
import { notesSegmentsToSpans } from '../presenter-view';
import { buildNotesPrintHtml } from './notes-print';

const run = (text: string) => ({ 'm:r': { 'm:t': text } });
const equation = (tree: Record<string, unknown>): TextSegment => ({
	text: '[Equation]',
	style: { color: '#ff0000' },
	equationXml: { 'm:oMath': tree },
});
const segments: TextSegment[] = [
	{ text: 'If <i> ', style: {} },
	equation({ 'm:f': { 'm:num': run('a'), 'm:den': run('<b>') } }),
	{ text: '\n', style: {}, isParagraphBreak: true },
	{ text: 'and ', style: {} },
	equation({}),
];
const slide = {
	id: 's1',
	slideNumber: 1,
	elements: [],
	notes: 'If <i> [Equation]\nand [Equation]',
	notesSegments: segments,
} as unknown as PptxSlide;

/** The notes of a printed document: what they say and the fractions in them. */
function printed(html: string) {
	const notes = new DOMParser().parseFromString(html, 'text/html').querySelector('.notes-text')!;
	return {
		text: notes.textContent,
		fractions: notes.querySelectorAll('math mfrac').length,
		injected: notes.querySelectorAll('i, b').length,
	};
}

describe('an equation in the notes outside their editor', () => {
	it('comes to the presenter as maths in the style of its run', () => {
		const spans = notesSegmentsToSpans(segments);
		expect(spans[1]).toMatchObject({ kind: 'text', style: { color: '#ff0000' } });
		expect(spans[1]).toHaveProperty('mathMl', expect.stringContaining('<mfrac>'));
		expect(spans[0]).not.toHaveProperty('mathMl');
		// One that says nothing is shown as its stand-in text.
		expect(spans[4]).toMatchObject({ text: '[Equation]' });
		expect(spans[4]).not.toHaveProperty('mathMl');
	});

	it('is printed as maths by the notes pane and by Print > Notes Pages', () => {
		expect(printed(buildNotesPrintHtml([slide], (n) => `Slide ${n}`))).toEqual({
			text: 'If <i> a<b>and [Equation]',
			fractions: 1,
			injected: 0,
		});
		const pages = (slides: PptxSlide[]) =>
			printed(
				buildPrintHtmlDocument({
					title: 'Notes',
					bodyHtml: buildNotesHtml(['data:image/png;base64,iVBORw0KGgo='], [0], slides),
					orientation: 'portrait',
					colorFilter: '',
					frameSlides: false,
				}),
			);
		expect(pages([slide])).toEqual({
			text: 'If <i> a<b>\nand [Equation]',
			fractions: 1,
			injected: 0,
		});
		// Notes a host changed as plain text only no longer say what their runs do.
		expect(pages([{ ...slide, notes: 'New [Equation]' }])).toMatchObject({
			text: 'New [Equation]',
			fractions: 0,
		});
	});
});
