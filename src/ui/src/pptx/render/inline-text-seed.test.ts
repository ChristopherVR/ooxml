// @vitest-environment happy-dom
import type { TextSegment, TextStyle } from 'ooxml-core/pptx';
import { afterEach, beforeAll, describe, expect, it } from 'vitest';

import { seedPlainInlineText } from './inline-text-seed';
import { loadSmallCapsEditor } from './small-caps-editor';

// The editors' small caps helper loads on demand; the view starts loading it on first use.
beforeAll(() => loadSmallCapsEditor());
afterEach(() => {
	document.body.replaceChildren();
});

function surface(): HTMLElement {
	const el = document.createElement('div');
	document.body.append(el);
	return el;
}

describe('seedPlainInlineText', () => {
	it('draws a small-caps run as view mode does, keeping the source text', () => {
		const segments: TextSegment[] = [
			{ text: 'Ab cd', style: { textCaps: 'small', fontSize: 20, strikethrough: true } },
		];
		const root = seedPlainInlineText(surface(), segments, 'Ab cd');
		const span = root.querySelector<HTMLElement>('[data-seg-idx="0"]')!;
		expect(span.textContent).toBe('Ab cd');
		expect(span.style.getPropertyValue('font-variant-caps')).toBe('');
		// The strike moves onto the parts; a small part is capitals at 0.8 of the run.
		expect(span.style.getPropertyValue('text-decoration')).toBe('');
		const small = [...span.querySelectorAll<HTMLElement>('[data-pptx-caps-part="small"]')];
		expect(small.map((piece) => piece.textContent)).toEqual(['b', 'cd']);
		for (const piece of small) {
			expect(piece.style.fontSize).toBe('0.8em');
			expect(piece.style.textTransform).toBe('uppercase');
			expect(piece.style.textDecoration).toBe('line-through');
		}
	});

	it('re-splits a small-caps run as it is typed into, keeping the caret', () => {
		const editor = surface();
		const root = seedPlainInlineText(
			editor,
			[{ text: 'Ab', style: { textCaps: 'small', fontSize: 20 } }],
			'Ab',
		);
		const span = root.querySelector<HTMLElement>('[data-seg-idx="0"]')!;
		// Type "C" then "d" at the end of the lowercase part "b", as the browser does.
		const part = span.querySelector('[data-pptx-caps-part="small"]')!.firstChild as Text;
		part.data = 'bCd';
		document.getSelection()!.collapse(part, 3);
		editor.dispatchEvent(new Event('input', { bubbles: true }));
		expect(span.textContent).toBe('AbCd');
		const parts = [...span.querySelectorAll('[data-pptx-caps-part]')];
		expect(
			parts.map((piece) => [piece.textContent, piece.getAttribute('data-pptx-caps-part')]),
		).toEqual([
			['A', ''],
			['b', 'small'],
			['C', ''],
			['d', 'small'],
		]);
		const selection = document.getSelection()!;
		const range = document.createRange();
		range.selectNodeContents(span);
		range.setEnd(selection.anchorNode!, selection.anchorOffset);
		expect(range.toString()).toBe('AbCd');
	});

	it('gives each run the substituted font chain, never the bare deck name', () => {
		const segments: TextSegment[] = [
			{ text: 'The Year Is', style: { fontFamily: 'Playfair Display', fontSize: 62 } },
		];
		const root = seedPlainInlineText(surface(), segments, 'The Year Is');
		const span = root.querySelector<HTMLElement>('[data-seg-idx="0"]');
		expect(span?.textContent).toBe('The Year Is');
		const family = span?.style.fontFamily ?? '';
		expect(family.startsWith('"Playfair Display"')).toBe(true);
		// The chain ends in a generic family, so a deck font that is not painted
		// falls back exactly as it does in view mode.
		expect(family).toMatch(/(sans-serif|serif|monospace)$/u);
	});

	it('applies the body autofit scale to run sizes', () => {
		const segments: TextSegment[] = [{ text: 'Shrunk', style: { fontSize: 40 } }];
		const textStyle: TextStyle = {
			fontSize: 40,
			autoFit: true,
			autoFitMode: 'normal',
			autoFitFontScale: 0.5,
		};
		const root = seedPlainInlineText(surface(), segments, 'Shrunk', textStyle);
		const span = root.querySelector<HTMLElement>('[data-seg-idx="0"]');
		expect(Number.parseFloat(span?.style.fontSize ?? '')).toBeLessThan(40);
	});

	it('keeps one text-flow container and the plain-text fallback', () => {
		const withSegments = surface();
		const root = seedPlainInlineText(
			withSegments,
			[
				{ text: 'a', style: {} },
				{ text: 'b', style: {} },
			],
			'ab',
		);
		expect(root.dataset.pptxTextFlow).toBe('');
		expect(withSegments.children).toHaveLength(1);
		expect(root.textContent).toBe('ab');

		const plain = surface();
		expect(seedPlainInlineText(plain, undefined, 'plain text')).toBe(plain);
		expect(plain.textContent).toBe('plain text');
	});
});
