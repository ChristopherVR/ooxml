import type { OpenXmlCoverageEvidence, OpenXmlCoverageFacet } from './openxml-coverage';

const ALL_FACETS: readonly OpenXmlCoverageFacet[] = ['parse', 'preserve', 'edit', 'serialize'];

export function testEvidence(
	test: string,
	anchors: readonly string[],
	facets: readonly OpenXmlCoverageFacet[] = ALL_FACETS,
): OpenXmlCoverageEvidence {
	return { test, anchors, facets };
}

/** Dirty-save round trip of table cell merge, direction, anchoring, overflow and diagonal borders. */
export const TABLE_CELL_DIRTY_SAVE_EVIDENCE = testEvidence(
	'src/__tests__/integration/table-cell-properties-dirty-save.test.ts',
	[
		'keeps merge state, text direction, anchoring, overflow and diagonal borders',
		'writes the same cells again from the saved deck',
	],
	['preserve'],
);

/** Dirty-save round trip of non-visual properties, locks, connection sites, crop, fill overlay and anchors. */
export const SHAPE_PROPERTIES_DIRTY_SAVE_EVIDENCE = testEvidence(
	'src/__tests__/integration/shape-properties-dirty-save.test.ts',
	[
		'keeps non-visual properties and locks, connection sites, crop, fill overlay and anchors',
		'writes the same shapes again from the saved deck',
	],
	['preserve'],
);

/** Dirty-save round trip of animation targets, behaviour attributes, trigger events and motion paths. */
export const ANIMATION_TIMING_DIRTY_SAVE_EVIDENCE = testEvidence(
	'src/__tests__/integration/animation-timing-dirty-save.test.ts',
	[
		'keeps sub-shape, chart and OLE chart targets, behaviour attributes, triggers and motion paths',
		'keeps them through a second dirty save of the saved deck',
	],
	['preserve'],
);

/** Dirty-save round trip of follow-text bullets, gradient settings, picture tiles and cell bevels. */
export const DRAWING_FILL_TEXT_DIRTY_SAVE_EVIDENCE = testEvidence(
	'src/__tests__/integration/drawing-fill-text-dirty-save.test.ts',
	[
		'keeps follow-text bullets, gradient settings, tile alignment and cell bevels',
		'keeps them through a second dirty save of the saved deck',
	],
	['preserve'],
);

/** Dirty-save round trip of placeholder identity, the show pen colour and the browse scrollbar. */
export const PLACEHOLDER_SHOW_DIRTY_SAVE_EVIDENCE = testEvidence(
	'src/__tests__/integration/placeholder-show-dirty-save.test.ts',
	[
		'keeps placeholder type and index, the pen colour and the hidden scrollbar',
		'keeps them through a second dirty save of the saved deck',
	],
	['preserve'],
);

/** Chart edit round trip of the 1904 date system, rounded corners, a rich title and user shapes. */
export const CHART_SPACE_DIRTY_SAVE_EVIDENCE = testEvidence(
	'src/__tests__/integration/chart-space-dirty-save.test.ts',
	[
		'keeps the 1904 date system, rounded corners, the title and user shapes',
		'keeps them through a second edit of the saved deck',
	],
	['preserve'],
);

/** Dirty-save round trip of SmartArt colour-list methods, layout direction and coherent 3D. */
export const SMARTART_PARTS_DIRTY_SAVE_EVIDENCE = testEvidence(
	'src/__tests__/integration/smartart-parts-dirty-save.test.ts',
	[
		'keeps colour-list methods and hue directions, the layout direction and coherent 3D',
		'keeps them through a second dirty save of the saved deck',
	],
	['preserve'],
);

/** Dirty-save round trip of a table style's diagonal borders. */
export const TABLE_STYLE_DIAGONAL_DIRTY_SAVE_EVIDENCE = testEvidence(
	'src/__tests__/integration/table-style-diagonal-dirty-save.test.ts',
	[
		'keeps the style-level tl2br and tr2bl borders',
		'keeps them through a second dirty save of the saved deck',
	],
	['preserve'],
);

/** Dirty-save round trip of an automatic OLE link and a linked video file. */
export const OLE_LINK_VIDEO_DIRTY_SAVE_EVIDENCE = testEvidence(
	'src/__tests__/integration/ole-link-video-dirty-save.test.ts',
	[
		'keeps an automatic OLE link and a linked video file with their targets',
		'keeps them through a second dirty save of the saved deck',
	],
	['preserve'],
);

/** Dirty-save round trip of a whole-diagram build entry in a slide's build list. */
export const DIAGRAM_BUILD_DIRTY_SAVE_EVIDENCE = testEvidence(
	'src/__tests__/integration/smartart-parts-dirty-save.test.ts',
	['keeps a whole-diagram build entry in the build list, save after save'],
	['preserve'],
);
