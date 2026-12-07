import { previewDiagramLayout } from '../../../diagram/layout-preview';
import type { SecurityCase } from '../case';

export const cases: readonly SecurityCase[] = [
	{
		name: 'an unrecognized SmartArt algorithm reports the normal approximation',
		limits: { ms: 2_000, heapMb: 64 },
		run() {
			const { drawing, mode, issues } = previewDiagramLayout({
				extentEmu: { width: 2_000_000, height: 1_000_000 },
				nodes: [{ id: 'a', text: 'Plan' }],
				source: {
					layoutXml:
						'<dgm:layoutDef xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram">' +
						'<dgm:layoutNode><dgm:alg type="futureLayout"/></dgm:layoutNode></dgm:layoutDef>',
				},
			});
			return {
				mode,
				hasFallbackNotice: issues.some(({ code }) => code === 'DIAGRAM_LAYOUT_APPROXIMATE'),
				hasShapes: Boolean(drawing?.shapes.length),
			};
		},
		expected: { mode: 'approximate', hasFallbackNotice: true, hasShapes: true },
	},
];
