import { expect, it } from 'vitest';
import type { PptxElement } from '../core/types/elements';
import type { ShapeStyle } from '../core/types/shape-style';
import { SvgExporter } from './SvgExporter';

const draw = (shapeStyle: ShapeStyle, more: object = {}) =>
	SvgExporter.exportSlide(
		{
			id: 's',
			rId: 'r',
			slideNumber: 1,
			elements: [
				{
					id: 'c',
					type: 'connector',
					x: 0,
					y: 0,
					width: 100,
					height: 50,
					shapeStyle: { strokeColor: '#FF0000', strokeWidth: 2, ...shapeStyle },
					...more,
				} as PptxElement,
			],
		},
		200,
		100,
	);

it('sizes line ends by the line width and points the start head away from the line', () => {
	const svg = draw({
		connectorStartArrow: 'oval',
		connectorEndArrow: 'triangle',
		connectorEndArrowWidth: 'lg',
		connectorEndArrowLength: 'sm',
	});
	expect(svg).toContain('orient="auto-start-reverse"');
	expect(svg).toContain('<ellipse cx="3" cy="3" rx="3" ry="3" fill="#FF0000" />');
	expect(svg).toContain('markerWidth="4" markerHeight="10"');
	expect(svg.match(/<marker /gu)).toHaveLength(2);
});

it('shares one marker between ends that look the same', () => {
	const svg = draw({ connectorStartArrow: 'stealth', connectorEndArrow: 'stealth' });
	expect(svg.match(/<marker /gu)).toHaveLength(1);
});

it('gives line ends to open freeforms and not to closed ones', () => {
	const freeform = (pathData: string) =>
		draw(
			{ connectorEndArrow: 'triangle' },
			{ type: 'shape', pathData, pathWidth: 100, pathHeight: 50 },
		);
	expect(freeform('M0 0 L100 50')).toContain('marker-end');
	expect(freeform('M0 0 L100 50 L0 50 Z')).not.toContain('marker');
});

it('draws custom dashes and line caps, and ignores dashes that are not numbers', () => {
	const dashes = (dash: number) =>
		draw({ lineCap: 'rnd', strokeDash: 'custom', customDashSegments: [{ dash, space: 100_000 }] });
	expect(dashes(300_000)).toContain('stroke-dasharray="6 2" stroke-linecap="round"');
	expect(dashes(Number.NaN)).not.toContain('stroke-dasharray');
});
