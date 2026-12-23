import { previewDiagramLayout } from '../../../diagram/layout-preview';
import type { SecurityCase } from '../case';

/** Entries of each list: the engine used to compare every constraint with every rule or constraint. */
const ENTRIES = 5_000;
const EXTENT = { width: 2_000_000, height: 1_000_000 };

export const cases: readonly SecurityCase[] = [
	{
		name: 'a SmartArt layout with thousands of constraints and rules on one node lays out in time',
		limits: { ms: 3_000, heapMb: 128 },
		run() {
			// A row of items, each far wider than the frame, that a rule lets give way: every fitting
			// step evaluates the row's list, and the items' own literal heights against it.
			const width = '<dgm:constr type="w" for="ch" forName="item" val="200"/>'.repeat(ENTRIES);
			const rule = '<dgm:rule type="w" for="ch" forName="item" val="0"/>'.repeat(ENTRIES);
			const height = '<dgm:constr type="h" val="20"/>'.repeat(ENTRIES);
			const { drawing, mode } = previewDiagramLayout({
				extentEmu: EXTENT,
				nodes: [
					{ id: 'a', text: 'Plan' },
					{ id: 'b', text: 'Build' },
				],
				source: {
					layoutXml:
						'<dgm:layoutDef xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram">' +
						'<dgm:layoutNode name="row"><dgm:alg type="lin"/>' +
						`<dgm:constrLst>${width}</dgm:constrLst><dgm:ruleLst>${rule}</dgm:ruleLst>` +
						'<dgm:forEach axis="ch" ptType="node"><dgm:layoutNode name="item">' +
						'<dgm:alg type="tx"/><dgm:shape type="rect"/><dgm:presOf axis="self"/>' +
						`<dgm:constrLst>${height}</dgm:constrLst>` +
						'</dgm:layoutNode></dgm:forEach></dgm:layoutNode></dgm:layoutDef>',
				},
			});
			const shapes = drawing?.shapes ?? [];
			return {
				mode,
				shapes: shapes.length,
				insideFrame: shapes.every(({ frame }) => frame.x + frame.width <= EXTENT.width + 9_525),
			};
		},
		expected: { mode: 'interpreted', shapes: 2, insideFrame: true },
	},
];
