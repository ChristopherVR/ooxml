import { SvgExporter } from 'ooxml-core/pptx';
import type { PptxSlide } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { embedSymbolFallbackFace, svgFileBlob } from './svg-file';
import { SYMBOL_FALLBACK_FAMILY } from '../../fonts/symbol-fallback';

const slide = (fontFamily: string, text: string): PptxSlide => ({
	id: 's',
	rId: 'rId2',
	slideNumber: 1,
	elements: [
		{
			type: 'text',
			id: 't',
			x: 0,
			y: 0,
			width: 400,
			height: 100,
			text,
			textSegments: [{ text, style: { fontFamily } }],
			textStyle: { fontFamily: 'Calibri', fontSize: 24 },
		},
	],
});

const rules = (svg: string) => svg.match(/@font-face/gu)?.length ?? 0;

describe('svgFileBlob', () => {
	const symbols = SvgExporter.exportSlide(slide('Wingdings', 'ü'), 960, 540);
	const plain = SvgExporter.exportSlide(slide('Georgia', 'Plain'), 960, 540);

	it('exports Wingdings text with a name for the face but no rule for it', () => {
		expect(symbols).toContain(SYMBOL_FALLBACK_FAMILY);
		expect(rules(symbols)).toBe(0);
	});

	it('embeds the bundled face once, as an inline data rule, in a slide that names it', async () => {
		const text = await svgFileBlob(symbols).text();
		expect(rules(text)).toBe(1);
		expect(text).toContain('src: url("data:font/woff2;base64,');
		expect(text).not.toMatch(/url\("https?:/u);
		expect(text.startsWith('<svg')).toBe(true);
		expect(text).toContain('<defs><style>@font-face');
		// Already carrying the rule: never doubled.
		expect(rules(embedSymbolFallbackFace(text))).toBe(1);
	});

	it('leaves a slide that does not name the face as it is', async () => {
		expect(await svgFileBlob(plain).text()).toBe(plain);
	});

	it('can be turned off', async () => {
		expect(await svgFileBlob(symbols, { embedSymbolFallback: false }).text()).toBe(symbols);
	});

	it('is an image/svg+xml file', () => {
		expect(svgFileBlob(plain).type).toBe('image/svg+xml;charset=utf-8');
	});
});
