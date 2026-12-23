import type { PptxElement } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { buildChartViewModel } from './chart-view-model';
import { setSvgAttrs } from './chart-view-model-dom-helpers';
import { buildConnectorGeometry } from './connector-path';
import { buildInkGroupStrokes } from './ink-group-strokes';
import { modelPaint, svgAttributeText } from './svg-paint';

const ELSEWHERE = 'url(https://example.test/a.svg#b)';
const box = { id: 'el', x: 0, y: 0, width: 400, height: 300 };

describe('colours of a model in SVG attributes', () => {
	it('gives way to the colour that stands in when it is none', () => {
		expect(modelPaint('#123456', '#000')).toBe('#123456');
		expect(modelPaint('', '#000')).toBe('');
		expect(modelPaint(undefined, '#000')).toBe('#000');
		expect(modelPaint(ELSEWHERE, '#000')).toBe('#000');
	});

	it('checks the attributes that take a paint, and no other', () => {
		expect(svgAttributeText('fill', ELSEWHERE)).toBeUndefined();
		expect(svgAttributeText('stop-color', ELSEWHERE)).toBeUndefined();
		expect(svgAttributeText('fill', 'url(#a)')).toBe('url(#a)');
		expect(svgAttributeText('fill', '')).toBe('');
		expect(svgAttributeText('d', 'M 0 0; L 1 1')).toBe('M 0 0; L 1 1');
		expect(svgAttributeText('width', 3)).toBe('3');
		expect(svgAttributeText('width', undefined)).toBeUndefined();
	});

	it('writes no such paint on an element', () => {
		const set: string[] = [];
		const element = { setAttribute: (name: string, value: string) => set.push(`${name}=${value}`) };
		setSvgAttrs(element as unknown as Element, { fill: ELSEWHERE, stroke: 'red', x: 1 });
		expect(set).toEqual(['stroke=red', 'x=1']);
	});

	it('draws a connector and ink in their default colour', () => {
		const line = {
			...box,
			type: 'connector',
			shapeType: 'line',
			shapeStyle: { strokeColor: ELSEWHERE },
		} as unknown as PptxElement;
		expect(buildConnectorGeometry(line).strokeColor).not.toContain('url');
		const ink = { ...box, type: 'ink', inkPaths: ['M 0 0 L 1 1'], inkColors: [ELSEWHERE] };
		const [stroke] = buildInkGroupStrokes(ink as never, { color: '#010203', width: 1 });
		expect(stroke?.color).toBe('#010203');
	});

	it('draws a chart from its palette, and leaves the model as it is', () => {
		const chart = (color?: string) => {
			const element = {
				...box,
				type: 'chart',
				chartData: {
					chartType: 'bar',
					categories: ['A', 'B'],
					series: [{ name: 'S', values: [1, 2], ...(color ? { color } : {}) }],
				},
			};
			return { element, vm: buildChartViewModel(element as unknown as PptxElement) };
		};
		const hostile = chart(ELSEWHERE);
		expect(hostile.vm).toEqual(chart().vm);
		expect(hostile.element.chartData.series[0]).toHaveProperty('color', ELSEWHERE);
		expect(JSON.stringify(chart('#abcdef').vm)).toContain('#abcdef');
	});
});
