/**
 * Shape-effect coverage closed in the 2026-09 ECMA-376 parity wave that had
 * no headroom in `openxml-coverage-effect-style-3d-theme.ts` (near the
 * 300-line file-size limit).
 */
import type { OpenXmlCoverageFacets } from './openxml-coverage';
import { SHAPE_PROPERTIES_DIRTY_SAVE_EVIDENCE, testEvidence } from './openxml-coverage-evidence';

const overrides: Record<string, OpenXmlCoverageFacets> = {};

function assign(ids: readonly string[], facets: OpenXmlCoverageFacets): void {
	for (const id of ids) {
		overrides[id] = facets;
	}
}

assign(['drawing:element:fillOverlay'], {
	parse: 'native',
	preserve: 'native',
	edit: 'native',
	serialize: 'native',
	note: "a:effectLst/a:fillOverlay as a direct sibling of shadow/glow/blur (CT_EffectList) is now extracted (extractFillOverlayStyle: @blend plus the overlay's own solid or first-gradient-stop colour and opacity) and written back (buildFillOverlayXml), so a shape whose only listed effect is a fill overlay renders its colour tint/blend instead of being silently dropped (issue D1-G3). This is a distinct code path from the a:effectDag form of fillOverlay and the a:blip/a:fillOverlay picture form, both already native under their own construct handling; the extractor keeps its own shapeFillOverlay* property names specifically so the two do not collide. A dirty save of a native deck writes the overlay back as authored.",
	evidence: [
		SHAPE_PROPERTIES_DIRTY_SAVE_EVIDENCE,
		testEvidence(
			'src/core/core/builders/shape-effect-codec-spec.test.ts',
			[
				'parses @blend and the a:solidFill colour+opacity of a direct effectLst fillOverlay',
				'reads the first gradient stop colour when the overlay uses a:gradFill',
				'returns an empty style when effectLst has no fillOverlay child',
				'does not collide with the effectDag fillOverlay fields (distinct property names)',
			],
			['parse'],
		),
		testEvidence(
			'src/core/core/builders/shape-effect-codec-spec.test.ts',
			[
				'builds a solid-colour a:fillOverlay with @blend and a:solidFill/a:srgbClr',
				'returns undefined when no fill overlay colour is set',
				'defaults @blend to "over" when unset',
			],
			['edit', 'serialize'],
		),
	],
});

assign(
	[
		'drawing:complexType:CT_ConnectionSiteList',
		'drawing:complexType:CT_ConnectionSite',
		'drawing:element:cxn',
		'drawing:element:cxnLst',
	],
	{
		parse: 'passthrough',
		preserve: 'native',
		edit: 'passthrough',
		serialize: 'passthrough',
		note: 'A custGeom-authored connection-site list is preserved verbatim through parse, model, and reload; it is not decomposed into a typed, independently editable field the way path commands are.',
		evidence: [
			testEvidence(
				'src/core/geometry/custom-geometry.test.ts',
				['preserves raw adjustment, guide, handle, connection, and text-rect data'],
				['parse', 'preserve', 'edit', 'serialize'],
			),
		],
	},
);

assign(
	[
		'drawing:element:cNvPr',
		'drawing:element:cNvSpPr',
		'drawing:element:cNvGrpSpPr',
		'drawing:element:cNvPicPr',
	],
	{
		parse: 'native',
		preserve: 'native',
		edit: 'native',
		serialize: 'native',
		note: 'Non-visual property containers are resolved per shape kind (sp/pic/cxnSp/graphicFrame/grpSp) and carry typed lock children through edits. A dirty save of a native deck writes the containers, their attributes and their lock children back as authored.',
		evidence: [
			SHAPE_PROPERTIES_DIRTY_SAVE_EVIDENCE,
			testEvidence(
				'src/core/core/runtime/PptxHandlerRuntimeElementActions.test.ts',
				[
					'should resolve p:cNvPr from p:nvSpPr for p:sp key',
					'should resolve p:cNvPr from p:nvPicPr for p:pic key',
					'should resolve p:cNvPr from p:nvGrpSpPr for p:grpSp key',
					'writes a:spLocks onto p:cNvSpPr for a shape',
					'writes a:grpSpLocks onto p:cNvGrpSpPr for a group',
				],
				['parse', 'edit', 'serialize'],
			),
		],
	},
);

export const OPENXML_SHAPE_EFFECTS_SUPPLEMENT_COVERAGE: Readonly<
	Record<string, OpenXmlCoverageFacets>
> = overrides;
