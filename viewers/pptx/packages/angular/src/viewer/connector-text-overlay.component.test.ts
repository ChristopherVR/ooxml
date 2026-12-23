import { getSubstituteFontFamily, type TextSegment, type TextStyle } from 'pptx-viewer-core';
/**
 * Unit tests for the pure label-geometry helpers extracted from
 * `connector-text-overlay.component.ts`.
 *
 * All tested functions are pure (no Angular dependency, no TestBed) so they
 * can run under plain vitest + happy-dom, matching the test-setup convention
 * used by the rest of the Angular package (see `connector-path.ts` tests).
 *
 * React / Vue references:
 *   packages/vue/src/viewer/components/ConnectorTextOverlay.vue
 */
import { describe, expect, it } from 'vitest';

import {
	buildOverlayBlockStyle,
	buildOverlayContainerStyle,
	buildSegmentStyle,
} from './connector-text-overlay.component';

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------

function seg(text: string, style: TextStyle = {}): TextSegment {
	return { text, style };
}

// ---------------------------------------------------------------------------
// buildOverlayContainerStyle
// ---------------------------------------------------------------------------

describe('buildOverlayContainerStyle', () => {
	it('defaults text-align to center when align is undefined', () => {
		const style = buildOverlayContainerStyle(undefined);
		expect(style.textAlign).toBe('center');
	});

	it('maps left / right / center alignment directly', () => {
		expect(buildOverlayContainerStyle('left').textAlign).toBe('left');
		expect(buildOverlayContainerStyle('right').textAlign).toBe('right');
		expect(buildOverlayContainerStyle('center').textAlign).toBe('center');
	});

	it('maps justify directly', () => {
		expect(buildOverlayContainerStyle('justify').textAlign).toBe('justify');
	});

	it('collapses "justLow" to justify', () => {
		expect(buildOverlayContainerStyle('justLow').textAlign).toBe('justify');
	});

	it('collapses "dist" to justify', () => {
		expect(buildOverlayContainerStyle('dist').textAlign).toBe('justify');
	});

	it('collapses "thaiDist" to justify', () => {
		expect(buildOverlayContainerStyle('thaiDist').textAlign).toBe('justify');
	});

	it('centres a label whose alignment is no alignment', () => {
		const align = 'url("a)b")' as unknown as TextStyle['align'];
		expect(buildOverlayContainerStyle(align).textAlign).toBe('center');
	});

	it('includes the fixed flex / positioning properties', () => {
		const style = buildOverlayContainerStyle(undefined);
		expect(style.position).toBe('absolute');
		expect(style.display).toBe('flex');
		expect(style.alignItems).toBe('center');
		expect(style.justifyContent).toBe('center');
		expect(style.overflow).toBe('hidden');
		expect(style.pointerEvents).toBe('none');
	});
});

// ---------------------------------------------------------------------------
// buildOverlayBlockStyle
// ---------------------------------------------------------------------------

describe('buildOverlayBlockStyle', () => {
	it('falls back to sensible defaults when textStyle is undefined', () => {
		const style = buildOverlayBlockStyle(undefined);
		expect(style.fontFamily).toBe('inherit');
		expect(style.fontSize).toBe('10px');
		expect(style.color).toBe('#000000');
		expect(style.fontWeight).toBe('normal');
		expect(style.fontStyle).toBe('normal');
		expect(style.textDecoration).toBe('none');
	});

	it('applies font family from textStyle', () => {
		const style = buildOverlayBlockStyle({ fontFamily: 'Arial' });
		expect(style.fontFamily).toBe(getSubstituteFontFamily('Arial'));
	});

	it('applies font size from textStyle (in points)', () => {
		const style = buildOverlayBlockStyle({ fontSize: 14 });
		expect(style.fontSize).toBe('14px');
	});

	it('applies colour from textStyle', () => {
		const style = buildOverlayBlockStyle({ color: '#ff0000' });
		expect(style.color).toBe('#ff0000');
	});

	it('applies bold weight', () => {
		const style = buildOverlayBlockStyle({ bold: true });
		expect(style.fontWeight).toBe('bold');
	});

	it('applies italic style', () => {
		const style = buildOverlayBlockStyle({ italic: true });
		expect(style.fontStyle).toBe('italic');
	});

	it('applies underline text decoration', () => {
		const style = buildOverlayBlockStyle({ underline: true });
		expect(style.textDecoration).toBe('underline');
	});

	it('includes the fixed block layout properties', () => {
		const style = buildOverlayBlockStyle(undefined);
		expect(style.padding).toBe('0 4px');
		expect(style.whiteSpace).toBe('pre-wrap');
		expect(style.lineHeight).toBe('1.2');
		expect(style.maxWidth).toBe('100%');
	});
});

// ---------------------------------------------------------------------------
// buildSegmentStyle
// ---------------------------------------------------------------------------

describe('buildSegmentStyle', () => {
	it('falls back to paragraph defaults when the run has no overrides', () => {
		const ts: TextStyle = {
			fontFamily: 'Calibri',
			fontSize: 12,
			color: '#333333',
			bold: true,
			italic: false,
			underline: false,
		};
		const style = buildSegmentStyle(seg('hello'), ts);
		expect(style.fontFamily).toBe(getSubstituteFontFamily('Calibri'));
		expect(style.color).toBe('#333333');
		expect(style.fontWeight).toBe('bold');
		expect(style.fontStyle).toBe('normal');
		expect(style.textDecoration).toBe('none');
		// font-size is only emitted when the run has an explicit value
		expect(style.fontSize).toBeUndefined();
	});

	it('run overrides take priority over paragraph defaults', () => {
		const ts: TextStyle = { color: '#000000', bold: false };
		const s = seg('bold run', { color: '#ff0000', bold: true });
		const style = buildSegmentStyle(s, ts);
		expect(style.color).toBe('#ff0000');
		expect(style.fontWeight).toBe('bold');
	});

	it('emits font-size in points when the run specifies one', () => {
		const s = seg('big', { fontSize: 20 });
		const style = buildSegmentStyle(s, undefined);
		expect(style.fontSize).toBe('20px');
	});

	it('keeps an unusual font name and colour inside their own properties', () => {
		const style = buildSegmentStyle(
			seg('a', { fontFamily: 'A, B;x:(', color: 'red}', bold: true }),
			undefined,
		);
		expect(style.fontFamily?.startsWith('"A, B;x:(", ')).toBe(true);
		expect(style).toMatchObject({ color: '#000000', fontWeight: 'bold' });
	});

	it('omits font-size when neither run nor paragraph has one', () => {
		const style = buildSegmentStyle(seg('text'), undefined);
		expect(style.fontSize).toBeUndefined();
	});

	it('defaults to black / normal / inherit when no styles are provided', () => {
		const style = buildSegmentStyle(seg('text'), undefined);
		expect(style.color).toBe('#000000');
		expect(style.fontWeight).toBe('normal');
		expect(style.fontStyle).toBe('normal');
		expect(style.fontFamily).toBe('inherit');
	});

	it('handles italic override from a run', () => {
		const style = buildSegmentStyle(seg('slant', { italic: true }), undefined);
		expect(style.fontStyle).toBe('italic');
	});

	it('handles underline override from a run', () => {
		const style = buildSegmentStyle(seg('under', { underline: true }), undefined);
		expect(style.textDecoration).toBe('underline');
	});

	it('inherits paragraph-level bold when the run does not set bold itself', () => {
		// ts has bold: true; the run style has bold: false (not explicitly set by author).
		// The Vue reference mirrors this: `s?.bold ? 'bold' : ts?.bold ? 'bold' : 'normal'`
		// a run-style `bold: false` still inherits paragraph bold because the ternary
		// evaluates `ts?.bold` as the fallback when `s?.bold` is falsy.
		const ts: TextStyle = { bold: true };
		const s = seg('inherits bold', { bold: false });
		const style = buildSegmentStyle(s, ts);
		// Paragraph bold propagates to the run.
		expect(style.fontWeight).toBe('bold');
	});
});
