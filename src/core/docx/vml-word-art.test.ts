import { describe, expect, it } from 'vitest';
import type { DrawingContext } from './drawing';
import { parseDrawing } from './drawing';
import { drawingShapeSvg } from './shape-svg';
import { MAX_TEXT_PATH_CHARS } from './shape-limits';
import { parseXml } from './xml';

const context: DrawingContext = {
	rels: new Map(),
	contentTypes: { defaults: new Map(), overrides: new Map() },
	mediaParts: new Set(),
};
const PLAIN = 'm0,0l21600,0m0,21600l21600,21600e';
const wordArt = (
	attributes: string,
	{ style = 'width:150pt;height:36pt', path = PLAIN, type = 'fitshape="t"', extra = '' } = {},
) =>
	parseDrawing(
		parseXml(
			`<w:pict xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"><v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" path="${path}"><v:path textpathok="t"/><v:textpath on="t" ${type}/></v:shapetype><v:shape type="#_x0000_t136" style="${style}" fillcolor="red" ${extra}><v:textpath ${attributes}/></v:shape></w:pict>`,
		).documentElement,
		context,
	);

describe('legacy WordArt', () => {
	it('stretches its text to the box, in the line or floating', () => {
		const inline = wordArt('string="Sale" style="font-family:&quot;Impact&quot;;font-weight:bold"');
		expect(inline.unsupported).toBeUndefined();
		expect(inline.shape?.textPath).toEqual({ lines: ['Sale'], fontFamily: 'Impact', bold: true });
		const svg = drawingShapeSvg(inline) ?? '';
		expect(svg).toContain('textLength="200"');
		expect(svg).toContain('lengthAdjust="spacingAndGlyphs"');
		expect(svg).toContain('>Sale</text>');
		// The guides of the text are not strokes.
		expect(svg).not.toContain('<path');
		const floating = wordArt('string="Sale"', {
			style: 'position:absolute;margin-left:10pt;width:150pt;height:36pt;rotation:90',
		});
		expect(floating.anchored).toBe(true);
		expect(floating.shape).toMatchObject({ rotation: 90, textPath: { lines: ['Sale'] } });
	});

	it('gives each line its share of the height and keeps their widths in proportion', () => {
		const image = wordArt('string="Long line&#10;abc" trim="t" style="v-text-align:left"');
		expect(image.shape?.textPath).toMatchObject({ lines: ['Long line', 'abc'], align: 'left' });
		const lengths = [...(drawingShapeSvg(image) ?? '').matchAll(/textLength="([\d.]+)"/gu)];
		expect(lengths.map((match) => Number(match[1]))).toEqual([200, 66.67]);
	});

	it('leaves a bent, unfitted or overlong text path as a placeholder', () => {
		for (const image of [
			wordArt('string="Arch"', { path: 'm0,21600qy10800,0,21600,21600e' }),
			wordArt('string="Slant"', { path: 'm0,5000l21600,0m0,21600l21600,16000e' }),
			wordArt('string="Along"', { type: 'fitshape="f"' }),
			wordArt(`string="${'x'.repeat(MAX_TEXT_PATH_CHARS + 1)}"`),
		]) {
			expect(image.shape).toBeUndefined();
			expect(image.unsupported).toBe('Legacy VML drawing');
		}
	});

	it('draws nothing for a hidden shape', () => {
		const size = 'width:150pt;height:36pt;visibility:hidden';
		const floating = wordArt('string="Draft"', { style: `position:absolute;${size}` });
		expect(floating).toMatchObject({ anchored: true, hidden: true });
		for (const image of [floating, wordArt('string="Draft"', { style: size })]) {
			expect(image.shape).toBeUndefined();
			expect(drawingShapeSvg(image)).toBeUndefined();
		}
	});

	it('takes a text path that is off for a plain shape', () => {
		const image = wordArt('on="f" string="Off"', {
			style: 'position:absolute;width:150pt;height:36pt',
		});
		expect(image.shape?.textPath).toBeUndefined();
		expect(image.shape?.vmlPaths).toBeDefined();
	});
});
