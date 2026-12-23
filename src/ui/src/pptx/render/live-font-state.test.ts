// @vitest-environment jsdom
import type { PptxElement, TextSegment } from 'ooxml-core/pptx';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { seedPlainInlineText } from './inline-text-seed';
import { createLiveFont, homeFontAtLiveSelection } from './live-font-state';

/** 24 px is 18 pt and 32 px is 24 pt. */
const runs: TextSegment[] = [
	{ text: 'small', style: { fontFamily: 'Arial', fontSize: 24 } },
	{ text: 'large', style: { fontFamily: 'Arial', fontSize: 32 } },
	{ text: 'serif', style: { fontFamily: 'Georgia', fontSize: 32 } },
];

const box = (textSegments: TextSegment[], textStyle = {}) =>
	({
		type: 'text',
		id: 'box',
		x: 0,
		y: 0,
		width: 200,
		height: 80,
		text: textSegments.map((run) => run.text).join(''),
		textStyle,
		textSegments,
	}) as PptxElement;

let surface: HTMLElement | undefined;
afterEach(() => {
	window.getSelection()?.removeAllRanges();
	surface?.remove();
	surface = undefined;
});

function edit(segments: TextSegment[]): void {
	surface = document.createElement('div');
	surface.dataset.inlineEditor = '';
	surface.contentEditable = 'true';
	document.body.append(surface);
	seedPlainInlineText(surface, segments, segments.map((run) => run.text).join(''), {});
}

/** Select from the text of run `from`, at its character `start`, to that of run `to`. */
function select(from: number, start: number, to = from, end = start): void {
	const text = (index: number) =>
		surface!.querySelector(`[data-seg-idx="${index}"]`)!.firstChild as Text;
	const range = document.createRange();
	range.setStart(text(from), start);
	range.setEnd(text(to), end);
	window.getSelection()!.removeAllRanges();
	window.getSelection()!.addRange(range);
}

describe('the font the Home tab shows', () => {
	it('is empty where the runs of the element differ', () => {
		const read = (segments: TextSegment[]) => homeFontAtLiveSelection({ element: box(segments) });
		expect(read(runs)).toEqual({ fontFamily: '', fontSize: '' });
		expect(read(runs.slice(0, 2))).toEqual({ fontFamily: 'Arial', fontSize: '' });
		expect(read(runs.slice(0, 1))).toEqual({ fontFamily: 'Arial', fontSize: 18 });
	});

	it('says nothing of a font that is not set', () => {
		expect(homeFontAtLiveSelection({ element: box([{ text: 'a', style: {} }]) })).toEqual({});
		expect(homeFontAtLiveSelection({ element: null })).toEqual({});
	});

	it('compares an unset font with the one it stands for', () => {
		const element = box([
			{ text: 'a', style: {} },
			{ text: 'b', style: { fontFamily: 'Aptos', fontSize: 24 } },
		]);
		const themed = homeFontAtLiveSelection({ element, themeFonts: { body: 'Aptos' } });
		expect([themed.fontFamily, themed.fontSize]).not.toContain('');
		expect(homeFontAtLiveSelection({ element, themeFonts: { body: 'Arial' } }).fontFamily).toBe('');
	});

	it('is that of the selected cells of a table', () => {
		const cell = (fontSize: number) => ({ text: 'x', style: { fontSize } });
		const element = {
			...box([]),
			type: 'table',
			tableData: { columnWidths: [0.5, 0.5], rows: [{ cells: [cell(12), cell(20)] }] },
		} as unknown as PptxElement;
		expect(homeFontAtLiveSelection({ element }).fontSize).toBe('');
		expect(homeFontAtLiveSelection({ element, cells: [] }).fontSize).toBe('');
		expect(homeFontAtLiveSelection({ element, cells: [{ row: 0, col: 1 }] }).fontSize).toBe(20);
	});

	it('follows the selection and the caret of the open editor', () => {
		edit(runs);
		const subject = { element: box(runs) };
		const live = createLiveFont();
		select(0, 1, 0, 3);
		expect(live.read(subject)).toEqual({ fontFamily: 'Arial', fontSize: 18 });
		const changed = vi.fn();
		const stop = live.subscribe(changed);
		select(1, 2);
		document.dispatchEvent(new Event('selectionchange'));
		expect(changed).toHaveBeenCalledOnce();
		expect(live.read(subject)).toEqual({ fontFamily: 'Arial', fontSize: 24 });
		// A move inside the same font redraws nothing.
		select(1, 3);
		document.dispatchEvent(new Event('selectionchange'));
		expect(changed).toHaveBeenCalledOnce();
		select(1, 2, 2, 2);
		document.dispatchEvent(new Event('selectionchange'));
		expect(live.read(subject)).toEqual({ fontFamily: '', fontSize: 24 });
		stop();
	});
});
