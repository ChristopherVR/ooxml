import { describe, expect, it } from 'vitest';
import type { VisioDocument, VisioShape } from 'ooxml-core/visio';
import { demoDocument } from 'ooxml-core/visio/ui';
import { renderPage } from './render-svg';

function cloneDoc(): VisioDocument {
	return structuredClone(demoDocument);
}

describe('SVG <defs> deduplication', () => {
	it('reuses identical arrowhead markers per side across repeated connectors', () => {
		const model = cloneDoc();
		const base = model.pages[0]!.shapes[0]!;
		const connectors: VisioShape[] = [];
		for (let i = 0; i < 6; i++) {
			connectors.push({
				...structuredClone(base),
				id: `c${i}`,
				name: `Connector ${i}`,
				kind: 'connector',
				geometry: [{ path: `M 0 ${i} L 2 ${i}`, fill: false, stroke: true }],
				style: {
					...base.style,
					lineColor: i < 4 ? '#112233' : '#445566',
					lineWidth: 0.02,
					linePattern: 1,
					lineOpacity: 1,
					startArrow: 4,
					endArrow: 4,
					startArrowSize: 2,
					endArrowSize: 2,
				},
			});
		}
		model.pages[0]!.shapes = connectors;
		const result = renderPage(model, model.pages[0]!);
		try {
			// 2 distinct colors x 2 sides = 4 markers total instead of 12.
			const markers = result.svg.querySelectorAll('defs marker');
			expect(markers).toHaveLength(4);
			const end0 = result.svg
				.querySelector('[data-shape-id="c0"] path')!
				.getAttribute('marker-end');
			const end1 = result.svg
				.querySelector('[data-shape-id="c1"] path')!
				.getAttribute('marker-end');
			const end4 = result.svg
				.querySelector('[data-shape-id="c4"] path')!
				.getAttribute('marker-end');
			expect(end0).toBe(end1);
			expect(end0).not.toBe(end4);
		} finally {
			result.dispose();
		}
	});

	it('reuses identical objectBoundingBox linear and radial gradients in <defs>', () => {
		const model = cloneDoc();
		const base = model.pages[0]!.shapes[0]!;
		const sharedLinear = {
			type: 'linear' as const,
			start: [0, 0] as [number, number],
			end: [1, 0] as [number, number],
			boundingBoxAngle: 45,
			stops: [
				{ offset: 0, color: '#ff0000', opacity: 1 },
				{ offset: 1, color: '#0000ff', opacity: 1 },
			],
		};
		const sharedRadial = {
			type: 'radial' as const,
			center: [0.5, 0.5] as [number, number],
			radius: 0.5,
			stops: [
				{ offset: 0, color: '#ffffff', opacity: 1 },
				{ offset: 1, color: '#222222', opacity: 1 },
			],
		};
		model.pages[0]!.shapes = [
			{
				...structuredClone(base),
				id: 'l1',
				style: { ...base.style, fillGradient: structuredClone(sharedLinear) },
			},
			{
				...structuredClone(base),
				id: 'l2',
				style: { ...base.style, fillGradient: structuredClone(sharedLinear) },
			},
			{
				...structuredClone(base),
				id: 'r1',
				style: { ...base.style, fillGradient: structuredClone(sharedRadial) },
			},
			{
				...structuredClone(base),
				id: 'r2',
				style: { ...base.style, fillGradient: structuredClone(sharedRadial) },
			},
		];
		const result = renderPage(model, model.pages[0]!);
		try {
			expect(result.svg.querySelectorAll('defs linearGradient')).toHaveLength(1);
			expect(result.svg.querySelectorAll('defs radialGradient')).toHaveLength(1);
			const fillL1 = result.svg.querySelector('[data-shape-id="l1"] path')!.getAttribute('fill');
			const fillL2 = result.svg.querySelector('[data-shape-id="l2"] path')!.getAttribute('fill');
			expect(fillL1).toBe(fillL2);
			const fillR1 = result.svg.querySelector('[data-shape-id="r1"] path')!.getAttribute('fill');
			const fillR2 = result.svg.querySelector('[data-shape-id="r2"] path')!.getAttribute('fill');
			expect(fillR1).toBe(fillR2);
		} finally {
			result.dispose();
		}
	});
});
