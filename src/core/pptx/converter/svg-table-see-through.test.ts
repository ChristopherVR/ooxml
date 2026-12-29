import { describe, expect, it } from 'vitest';

import { applyCellFillStyle } from '../core/core/builders/table-cell-fill-border-helpers';
import { writeCellFill } from '../core/core/runtime/table-cell-save-helpers';
import type { XmlObject } from '../core/types/common';
import type { PptxElement } from '../core/types/elements';
import type { PptxTableCellStyle } from '../core/types/table';
import { SvgExporter } from './SvgExporter';

const color = (val: string, amt?: number) => ({
	'a:srgbClr': { '@_val': val, ...(amt && { 'a:alpha': { '@_val': String(amt) } }) },
});

const context = {
	emuPerPx: 9525,
	ensureArray: (value: unknown) => (Array.isArray(value) ? value : [value]),
	parseColor: (node: XmlObject | undefined) =>
		node && `#${(node['a:srgbClr'] as XmlObject)['@_val'] as string}`,
	extractColorOpacity: (node: XmlObject | undefined) => {
		const alpha = (node?.['a:srgbClr'] as XmlObject | undefined)?.['a:alpha'] as XmlObject;
		return alpha && Number(alpha['@_val']) / 100_000;
	},
	resolveCellImagePath: () => 'ppt/media/image1.png',
};

function parse(cellProperties: XmlObject): PptxTableCellStyle {
	const style: PptxTableCellStyle = {};
	applyCellFillStyle(cellProperties, style, context);
	return style;
}

describe('a see-through table cell fill', () => {
	it('reads the alpha of a solid, pattern and picture fill', () => {
		expect(parse({ 'a:solidFill': color('FF0000', 50_000) }).backgroundAlpha).toStrictEqual({
			of: '#FF0000',
			opacity: 0.5,
		});
		expect(parse({ 'a:solidFill': color('FF0000') }).backgroundAlpha).toBeUndefined();
		const pattern = parse({
			'a:pattFill': {
				'@_prst': 'pct20',
				'a:fgClr': color('FF0000', 25_000),
				'a:bgClr': color('FFFFFF'),
			},
		});
		expect(pattern.patternFillForegroundAlpha?.opacity).toBe(0.25);
		expect(pattern.patternFillBackgroundAlpha).toBeUndefined();
		expect(
			parse({
				'a:blipFill': {
					'a:blip': { '@_r:embed': 'rId2', 'a:alphaModFix': { '@_amt': '40000' } },
				},
			}).backgroundImageFillOpacity,
		).toBe(0.4);
	});

	it('keeps the alpha on save only while the colour is the one it came with', () => {
		const style = parse({
			'a:pattFill': { '@_prst': 'pct20', 'a:fgClr': color('FF0000', 50_000) },
		});
		const written = (next: PptxTableCellStyle) => {
			const tcPr: XmlObject = {};
			writeCellFill(tcPr, next);
			return JSON.stringify(tcPr);
		};
		expect(written(style)).toContain('"a:alpha":{"@_val":"50000"}');
		expect(written({ ...style, patternFillForeground: '#00FF00' })).not.toContain('a:alpha');
	});

	it('is drawn see-through in SVG, over the table background', () => {
		const svg = (style: PptxTableCellStyle) =>
			SvgExporter.exportSlide(
				{
					id: 's',
					rId: 'r',
					slideNumber: 1,
					elements: [
						{
							id: 't',
							type: 'table',
							x: 0,
							y: 0,
							width: 100,
							height: 50,
							tableData: {
								columnWidths: [1],
								tableFill: { schemeColor: '', color: '#00C800' },
								rows: [{ height: 50, cells: [{ text: '', style }] }],
							},
						} as unknown as PptxElement,
					],
				},
				200,
				200,
				{ physicalTextSize: true },
			);
		const solid = svg(parse({ 'a:solidFill': color('FF0000', 50_000) }));
		expect(solid.indexOf('#00C800')).toBeLessThan(solid.indexOf('rgba(255, 0, 0, 0.5)'));
		expect(solid).toContain('rgba(255, 0, 0, 0.5)');
		const pattern = svg(
			parse({ 'a:pattFill': { '@_prst': 'pct20', 'a:fgClr': color('FF0000', 50_000) } }),
		);
		expect(pattern).toContain('rgba(255, 0, 0, 0.5)');
		const picture = svg({
			fillMode: 'image',
			backgroundImageFillData: 'data:image/png;base64,iVBORw0KGgo=',
			backgroundImageFillOpacity: 0.4,
		});
		expect(picture).toContain('opacity="0.4"');
	});
});
