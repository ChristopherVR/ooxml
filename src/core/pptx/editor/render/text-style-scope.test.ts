/**
 * text-style-scope.test.ts: a `TextStyle` update carries both body-level
 * (`a:bodyPr` / paragraph geometry the block builder reads from
 * `element.textStyle` only) and run-level keys. When an inline selection is
 * active the run keys go to the selected runs and the body keys MUST still
 * reach `element.textStyle`, or Increase Indent does nothing.
 */

import type { PptxElement, TextSegment } from '../../core/types';
import { describe, expect, it } from 'vitest';

import {
	BODY_TEXT_STYLE_KEYS,
	isBodyTextStyleKey,
	overrideParagraphIndents,
	applyToSelectedParagraphs,
	overrideParagraphProperties,
	paragraphOverridePatch,
	reconcileDecorationFlags,
	splitTextStyleUpdate,
	withExclusiveLineSpacing,
} from './text-style-scope';

const seg = (text: string, style: TextSegment['style'] = {}): TextSegment => ({ text, style });

describe('body text style keys', () => {
	it('names every key text-block-style reads from element.textStyle only', () => {
		for (const key of [
			'paragraphMarginLeft',
			'paragraphMarginRight',
			'paragraphIndent',
			'vAlign',
			'textDirection',
			'columnCount',
			'columnSpacing',
			'textWrap',
			'autoFit',
			'autoFitMode',
			'bodyInsetLeft',
			'bodyInsetTop',
			'bodyInsetRight',
			'bodyInsetBottom',
			'lineSpacing',
			'paragraphSpacingBefore',
			'paragraphSpacingAfter',
			'textWarpPreset',
		]) {
			expect(isBodyTextStyleKey(key)).toBeTruthy();
		}
	});

	it('leaves run-level keys to the selected runs', () => {
		for (const key of ['bold', 'italic', 'underline', 'strikethrough', 'fontSize', 'color']) {
			expect(BODY_TEXT_STYLE_KEYS.has(key as never)).toBeFalsy();
		}
	});
});

describe('splitTextStyleUpdate', () => {
	it('partitions an update into body and run halves', () => {
		const split = splitTextStyleUpdate({
			paragraphMarginLeft: 24,
			bold: true,
			vAlign: 'middle',
			fontSize: 12,
		});
		expect(split.body).toStrictEqual({ paragraphMarginLeft: 24, vAlign: 'middle' });
		expect(split.run).toStrictEqual({ bold: true, fontSize: 12 });
	});

	it('keeps an explicit undefined so a clear still reaches its target', () => {
		const split = splitTextStyleUpdate({ highlightColor: undefined, textWrap: undefined });
		expect('highlightColor' in split.run).toBeTruthy();
		expect('textWrap' in split.body).toBeTruthy();
	});
});

describe('reconcileDecorationFlags', () => {
	it('drops the body flag once a run no longer carries it, keeping the others decorated', () => {
		const segments = [seg('keep'), seg('plain', { underline: false })];
		const next = reconcileDecorationFlags(segments, { underline: true, fontSize: 18 }, [
			'underline',
		]);
		expect(next.textStyle).toStrictEqual({ fontSize: 18 });
		expect(next.textSegments[0].style.underline).toBeTruthy();
		expect(next.textSegments[1].style.underline).toBeFalsy();
	});

	it('promotes the body flag when every content run agrees', () => {
		const segments = [
			seg('a', { bold: true }),
			{ text: '\n', style: {}, isParagraphBreak: true },
			seg('b', { bold: true }),
		];
		const next = reconcileDecorationFlags(segments, {}, ['bold']);
		expect(next.textStyle.bold).toBeTruthy();
		expect(next.textSegments).toStrictEqual(segments);
	});

	it('only touches the flags it is asked about', () => {
		const segments = [seg('a', { italic: false })];
		const next = reconcileDecorationFlags(segments, { italic: true, bold: true }, ['bold']);
		expect(next.textStyle).toStrictEqual({ italic: true, bold: true });
	});
});

describe('withExclusiveLineSpacing', () => {
	it('clears the exact size when a multiplier is set, and the reverse', () => {
		expect(withExclusiveLineSpacing({ lineSpacing: 2 })).toStrictEqual({
			lineSpacing: 2,
			lineSpacingExactPt: undefined,
		});
		expect(withExclusiveLineSpacing({ lineSpacingExactPt: 12 })).toStrictEqual({
			lineSpacingExactPt: 12,
			lineSpacing: undefined,
		});
	});

	it('leaves an update that names both modes, or neither, alone', () => {
		expect(withExclusiveLineSpacing({ lineSpacing: 1, lineSpacingExactPt: 9 })).toStrictEqual({
			lineSpacing: 1,
			lineSpacingExactPt: 9,
		});
		expect(withExclusiveLineSpacing({ bold: true })).toStrictEqual({ bold: true });
	});
});

describe('overrideParagraphProperties', () => {
	const para = (paragraphProperties: TextSegment['paragraphProperties']): TextSegment => ({
		text: 'a',
		style: {},
		paragraphProperties,
	});

	it('replaces an authored exact line spacing with the new multiplier', () => {
		const [out] = overrideParagraphProperties(
			[para({ lineSpacingExactPt: 14.3, paragraphMarginLeft: 0 })],
			withExclusiveLineSpacing({ lineSpacing: 2 }),
		);
		expect(out?.paragraphProperties).toStrictEqual({ paragraphMarginLeft: 0, lineSpacing: 2 });
	});

	it('rewrites an authored indent', () => {
		const [out] = overrideParagraphProperties([para({ paragraphMarginLeft: 0 })], {
			paragraphMarginLeft: 24,
		});
		expect(out?.paragraphProperties).toStrictEqual({ paragraphMarginLeft: 24 });
	});

	it('writes a key a declaring paragraph lacks, since it is saved with what it declares', () => {
		const segment = para({ align: 'left' });
		const plain = seg('b');
		const out = overrideParagraphProperties([segment, plain], {
			lineSpacing: 2,
			paragraphIndent: 5,
		});
		expect(out[0]?.paragraphProperties).toStrictEqual({
			align: 'left',
			lineSpacing: 2,
			paragraphIndent: 5,
		});
		expect(out[1]).toBe(plain);
	});

	it('overrides conflicting inherited spacing only at paragraph starts', () => {
		const source: TextSegment[] = [
			para({ lineSpacing: 1.2, align: 'center' }),
			seg('tail'),
			{ text: '\n', isParagraphBreak: true },
			{ text: 'second', paragraphLevel: 1 },
			seg('tail'),
		];
		const before = structuredClone(source);
		const inherited = { 0: { lineSpacing: 1.2 }, 1: { lineSpacingExactPt: 18 } };
		const out = overrideParagraphProperties(
			source,
			withExclusiveLineSpacing({ lineSpacing: 1.2 }),
			inherited,
		);
		expect(out[0]?.paragraphProperties).toEqual({ lineSpacing: 1.2, align: 'center' });
		expect(out[3]?.paragraphProperties).toEqual({ lineSpacing: 1.2 });
		expect(out[1]).toBe(source[1]);
		expect(out[2]).toBe(source[2]);
		expect(out[4]).toBe(source[4]);
		expect(source).toEqual(before);
		expect(inherited).toEqual({ 0: { lineSpacing: 1.2 }, 1: { lineSpacingExactPt: 18 } });
	});

	it('leaves matching inheritance and unrelated paragraph geometry unpinned', () => {
		const source = [seg('first'), { text: '\n', isParagraphBreak: true }, seg('second')];
		const out = overrideParagraphProperties(
			source,
			{ lineSpacing: 1.2, paragraphIndent: 5 },
			{ 0: { lineSpacing: 1.2 } },
		);
		expect(out).toEqual(source);
		expect(out.every((segment, index) => segment === source[index])).toBe(true);
	});

	it('recognises legacy paragraph separators without treating soft breaks as paragraphs', () => {
		const source: TextSegment[] = [
			seg('first'),
			{ text: '\n', isLineBreak: true },
			seg('continued'),
			{ text: '\n' },
			seg('second'),
		];
		const out = overrideParagraphProperties(
			source,
			withExclusiveLineSpacing({ lineSpacing: 1.2 }),
			{ 0: { lineSpacing: 1.5 } },
		);
		expect(out[0]?.paragraphProperties).toEqual({ lineSpacing: 1.2 });
		expect(out[2]).toBe(source[2]);
		expect(out[4]?.paragraphProperties).toEqual({ lineSpacing: 1.2 });
	});

	it.each(['bullet', 'numbered'])(
		'uses the %s marker and empty terminator as paragraph carriers',
		(kind) => {
			const marker: TextSegment =
				kind === 'bullet'
					? { text: '• ', bulletInfo: { char: '•' } }
					: { text: '1. ', bulletInfo: { autoNumType: 'arabicPeriod', paragraphIndex: 0 } };
			const source: TextSegment[] = [
				marker,
				seg('content'),
				{ text: '\n' },
				{ text: '\n' },
				{ text: 'nested', paragraphLevel: 1 },
			];
			const out = overrideParagraphProperties(
				source,
				withExclusiveLineSpacing({ lineSpacing: 1.2 }),
				{ 0: { lineSpacing: 1.5 }, 1: { paragraphSpacingAfter: 12 } },
			);
			expect(out[0]?.paragraphProperties).toEqual({ lineSpacing: 1.2 });
			expect(out[0]?.bulletInfo).toBe(marker.bulletInfo);
			expect(out[1]).toBe(source[1]);
			expect(out[2]).toBe(source[2]);
			expect(out[3]?.paragraphProperties).toEqual({ lineSpacing: 1.2 });
			// A nested paragraph is saved with only what it declares.
			expect(out[4]?.paragraphProperties).toEqual({ lineSpacing: 1.2 });
		},
	);
});

describe('paragraph overrides and run-level keys', () => {
	const segment: TextSegment = {
		text: 'a',
		style: {},
		paragraphProperties: { align: 'left', rtl: true },
	};

	it('rewrites an authored alignment and direction', () => {
		const [out] = overrideParagraphProperties([segment], { align: 'center', rtl: false });
		expect(out?.paragraphProperties).toStrictEqual({ align: 'center', rtl: false });
	});

	it('leaves run keys alone', () => {
		expect(overrideParagraphProperties([segment], { bold: true })[0]).toBe(segment);
	});
});

describe('applyToSelectedParagraphs', () => {
	const source: TextSegment[] = [
		{ text: 'One', style: {}, paragraphProperties: { align: 'left' } },
		{ text: '\n', style: {}, isParagraphBreak: true },
		{ text: 'Two', style: {} },
		{ text: ' more', style: {} },
		{ text: '\n', style: {}, isParagraphBreak: true },
		{ text: 'Three', style: {}, paragraphProperties: { align: 'left' } },
	];

	it('aligns every run of the touched paragraph and nothing else', () => {
		const out = applyToSelectedParagraphs(source, 3, 3, { align: 'center' }, { lineSpacing: 2 });
		expect(out.map((segment) => segment.style?.align)).toEqual([
			undefined,
			undefined,
			'center',
			'center',
			'center',
			undefined,
		]);
		// It showed the body's spacing; now that it declares something, it has to say so.
		expect(out[2]?.paragraphProperties).toEqual({ align: 'center', lineSpacing: 2 });
		expect(out[0]).toBe(source[0]);
		expect(out[5]).toBe(source[5]);
	});

	it('rewrites what each selected paragraph declared', () => {
		const out = applyToSelectedParagraphs(source, 0, 3, { align: 'right' }, undefined);
		expect(out[0]?.paragraphProperties).toEqual({ align: 'right' });
		expect(out[2]?.paragraphProperties).toEqual({ align: 'right' });
		expect(out[5]).toBe(source[5]);
	});
});

describe('overrideParagraphIndents', () => {
	const el = (paragraphIndents?: { marginLeft?: number; indent?: number }[]) =>
		({ type: 'text', id: 't', x: 0, y: 0, width: 10, height: 10, paragraphIndents }) as PptxElement;

	it('applies an element-wide indent to every paragraph the renderer indents', () => {
		const out = overrideParagraphIndents(el([{ marginLeft: 0, indent: -6 }, {}]), {
			paragraphMarginLeft: 24,
		});
		expect(out.paragraphIndents).toStrictEqual([
			{ marginLeft: 24, indent: -6 },
			{ marginLeft: 24 },
		]);
	});

	it('is empty without parsed indents or an indent update', () => {
		expect(overrideParagraphIndents(el(), { paragraphMarginLeft: 24 })).toStrictEqual({});
		expect(overrideParagraphIndents(el([{}]), { lineSpacing: 2 })).toStrictEqual({});
	});
});

describe('paragraphOverridePatch', () => {
	it('sends no segments when no paragraph declares the changed key', () => {
		const el = {
			type: 'text',
			id: 't',
			x: 0,
			y: 0,
			width: 10,
			height: 10,
			textSegments: [{ text: 'a', style: {}, paragraphProperties: { align: 'left' } }],
		} as PptxElement;
		expect(paragraphOverridePatch(el, { vAlign: 'middle' })).toStrictEqual({});
	});
});
