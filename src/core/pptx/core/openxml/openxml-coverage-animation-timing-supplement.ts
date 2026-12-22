/**
 * Animation-timing coverage closed in the 2026-09 ECMA-376 parity wave
 * (issues P2-G1 through P2-G6), split out because
 * `openxml-coverage-animation-timing.ts` has little headroom left before the
 * 300-line file-size limit.
 */
import type { OpenXmlCoverageFacets } from './openxml-coverage';
import { ANIMATION_TIMING_DIRTY_SAVE_EVIDENCE, testEvidence } from './openxml-coverage-evidence';

const overrides: Record<string, OpenXmlCoverageFacets> = {};

function assign(ids: readonly string[], facets: OpenXmlCoverageFacets): void {
	for (const id of ids) {
		overrides[id] = facets;
	}
}

assign(['presentation:element:subSp'], {
	parse: 'native',
	preserve: 'native',
	edit: 'native',
	serialize: 'native',
	note: 'p:tgtEl/p:spTgt/p:subSp (targeting one shape inside a group for an animation) now round-trips through the typed animation target (issue P2-G1), including dropping the node again when the model no longer carries a sub-shape id. A dirty save of a native deck writes it back as authored.',
	evidence: [
		ANIMATION_TIMING_DIRTY_SAVE_EVIDENCE,
		testEvidence(
			'src/core/services/animation-target-build-helpers.test.ts',
			[
				'round-trips a p:subSp sub-shape target (grouped shape animation)',
				'removes p:subSp when the model no longer carries a subShapeId',
			],
			['parse', 'edit', 'serialize'],
		),
	],
});

assign(['presentation:element:graphicEl'], {
	parse: 'native',
	preserve: 'native',
	edit: 'native',
	serialize: 'native',
	note: "p:tgtEl/p:graphicEl (targeting a chart series or diagram category from an animation) now round-trips through the typed animation target (issue P2-G2). Since wave 2 (W2-B), render-side resolution of the reveal against the target's authored series/category index is native for CHARTS: packages/shared's chart-reveal-descriptor.ts derives the reveal directly from which authored graphicEl-carrying steps have fired, in whatever order PowerPoint's own 'Reverse Order' authored them, and chart-build.ts's resolveRevealedChartData consumes it in place of the old click-count proxy whenever every fired step for a chart carries index data (falling back to the progress-based reveal for a mixed or un-indexed deck). The diagram (p:bldDgm) counterpart of this same per-index reveal is now also native: packages/shared's diagram-reveal-descriptor.ts (resolveDiagramRevealDescriptor, collectDiagramBuildInfo) plus diagram-drawing-shape-reveal.ts derive the SmartArt build reveal from p:bldDgm/p:bldSub/a:bldDgm and each shape's p:graphicEl/a:dgm/@id + @bldStep, wired into all five bindings and covered by e2e/smartart-build-reveal.spec.ts. Render has no tracked facet in this manifest either way; see limitations. A dirty save of a native deck writes it back as authored.",
	evidence: [
		ANIMATION_TIMING_DIRTY_SAVE_EVIDENCE,
		testEvidence(
			'src/core/services/animation-target-build-helpers.test.ts',
			[
				'round-trips a p:graphicEl chart series target',
				'round-trips a p:graphicEl diagram category target',
			],
			['parse', 'edit', 'serialize'],
		),
	],
});

assign(['presentation:element:oleChartEl'], {
	parse: 'native',
	preserve: 'native',
	edit: 'native',
	serialize: 'native',
	note: 'p:tgtEl/p:oleChartEl (targeting a legacy OLE chart sub-element from an animation) now round-trips through the typed animation target (issue P2-G3); the raw XML already round-tripped it losslessly as unmodelled passthrough before this wave, so this is a typed-model upgrade rather than a data-loss fix. No rendering of an OLE-chart sub-element reveal exists in this project, by design (OLE chart content is a static preview image). A dirty save of a native deck writes it back as authored.',
	evidence: [
		ANIMATION_TIMING_DIRTY_SAVE_EVIDENCE,
		testEvidence(
			'src/core/services/animation-target-build-helpers.test.ts',
			['round-trips a p:oleChartEl legacy OLE chart sub-element target'],
			['parse', 'edit', 'serialize'],
		),
	],
});

const BEHAVIOUR_ATTRIBUTES_PARSE_EVIDENCE = testEvidence(
	'src/core/services/native-animation-cbhvr-attrs.test.ts',
	[
		'parses additive, accumulate, xfrmType, and override',
		'returns undefined for a cBhvr with none of the four attributes',
		'returns undefined for an unrecognised value',
		'returns undefined for a missing cBhvr node',
	],
	['parse'],
);

/** Edits that leave an imported effect's behaviour attributes as authored. */
const BEHAVIOUR_ATTRIBUTES_TIMING_EDIT_EVIDENCE = testEvidence(
	'src/__tests__/integration/animation-behavior-attributes-edit.test.ts',
	['keeps additive, accumulate, xfrmType, override and calcmode through a duration edit'],
	['edit'],
);

const BEHAVIOUR_ATTRIBUTES_CODE_EDIT_EVIDENCE = testEvidence(
	'src/__tests__/integration/animation-behavior-attributes-edit.test.ts',
	['sets, removes and saves them on the value behaviours of one effect'],
	['edit'],
);

/** Presets whose authored behaviour tree carries the attributes PowerPoint writes. */
const BEHAVIOUR_ATTRIBUTES_PRESET_EVIDENCE = testEvidence(
	'src/__tests__/integration/animation-behavior-attributes-edit.test.ts',
	["writes Fly In's additive and Color Typewriter's override and discrete calcmode"],
	['edit'],
);

assign(['presentation:attribute:additive', 'presentation:attribute:override'], {
	parse: 'native',
	preserve: 'native',
	edit: 'partial',
	serialize: 'unassessed',
	note: "p:cBhvr's additive and override attributes (CT_TLCommonBehaviorData, issue P2-G4) are extracted onto the typed PptxNativeAnimation (cBhvrAdditive, cBhvrOverride). Nothing consumes them at playback. editNativeBehaviorAttributes sets them from code on the value behaviours of an imported effect; the editor has no control for them, so edit is partial: authoring an entrance or exit preset (or changing an effect's preset) writes PowerPoint's own captured behaviour tree for it, with the values PowerPoint writes (Fly In's additive=\"base\", Color Typewriter's override=\"childStyle\"), and a timing edit of an imported effect (editNativeEffectTiming, a duration change) keeps the authored values. No preset writes mult, repl or none. A dirty save of a native deck writes them back as authored. Serialize stays unassessed: no test checks the emitted markup against the schema.",
	evidence: [
		ANIMATION_TIMING_DIRTY_SAVE_EVIDENCE,
		BEHAVIOUR_ATTRIBUTES_PARSE_EVIDENCE,
		BEHAVIOUR_ATTRIBUTES_TIMING_EDIT_EVIDENCE,
		BEHAVIOUR_ATTRIBUTES_CODE_EDIT_EVIDENCE,
		BEHAVIOUR_ATTRIBUTES_PRESET_EVIDENCE,
	],
});

assign(['presentation:attribute:accumulate', 'presentation:attribute:xfrmType'], {
	parse: 'native',
	preserve: 'native',
	edit: 'partial',
	serialize: 'unassessed',
	note: "p:cBhvr's accumulate and xfrmType attributes (CT_TLCommonBehaviorData, issue P2-G4) are extracted onto the typed PptxNativeAnimation (cBhvrAccumulate, cBhvrXfrmType). Nothing consumes them at playback (accumulate=\"always\" iteration scaling is not implemented). editNativeBehaviorAttributes sets them from code on the value behaviours of an imported effect; the editor has no control for them and no authored preset writes either, so edit is partial. A timing edit of the effect that carries them (editNativeEffectTiming, a duration change) keeps them as authored; changing the effect's preset replaces its behaviour tree with the new preset's, which carries neither. A dirty save of a native deck writes them back as authored. Serialize stays unassessed: no test checks the emitted markup against the schema.",
	evidence: [
		ANIMATION_TIMING_DIRTY_SAVE_EVIDENCE,
		BEHAVIOUR_ATTRIBUTES_PARSE_EVIDENCE,
		BEHAVIOUR_ATTRIBUTES_TIMING_EDIT_EVIDENCE,
		BEHAVIOUR_ATTRIBUTES_CODE_EDIT_EVIDENCE,
	],
});

assign(['presentation:attribute:calcmode'], {
	parse: 'native',
	preserve: 'native',
	edit: 'partial',
	serialize: 'unassessed',
	note: 'p:anim/@calcmode (ST_TLAnimateBehaviorCalcMode: discrete/lin/fmla, issue P2-G5) is parsed and normalised, and consumed at playback: a "discrete" calc mode steps its opacity or colour keyframes instead of interpolating between them (animation-timeline-absolute.ts). editNativeBehaviorAttributes sets it from code on an imported effect; the editor has no control for it, so edit is partial: authoring a preset writes the calc mode PowerPoint writes for it (lin on most captured trees, discrete on Color Typewriter and Blink), and a timing edit of an imported effect (editNativeEffectTiming, a duration change) keeps the authored value. No preset writes fmla. A dirty save of a native deck writes it back as authored. Serialize stays unassessed: no test checks the emitted markup against the schema.',
	evidence: [
		ANIMATION_TIMING_DIRTY_SAVE_EVIDENCE,
		testEvidence(
			'src/core/services/native-animation-cbhvr-attrs.test.ts',
			[
				'normalizes discrete/lin/fmla and rejects anything else',
				"finds @_calcmode on the winning p:anim node ('discrete' style toggle)",
				'returns undefined when no p:anim carries @_calcmode',
			],
			['parse'],
		),
		BEHAVIOUR_ATTRIBUTES_TIMING_EDIT_EVIDENCE,
		BEHAVIOUR_ATTRIBUTES_CODE_EDIT_EVIDENCE,
		BEHAVIOUR_ATTRIBUTES_PRESET_EVIDENCE,
	],
});

assign(['presentation:attribute:evt', 'presentation:simpleType:ST_TLTriggerEvent'], {
	parse: 'native',
	preserve: 'native',
	edit: 'partial',
	serialize: 'partial',
	note: 'p:cond/@evt (the trigger-condition event domain) recognises all 11 ST_TLTriggerEvent values PowerPoint can author: onBegin/onEnd/begin/end, onClick/onDblClick, onMouseOver/onMouseOut, onNext/onPrev, and onStopAudio (VALID_CONDITION_EVENTS in native-animation-helpers.ts). Parsing all of them is native. A dirty save of a native deck writes it back as authored. Authoring writes onBegin, onClick (Trigger > On Click of a shape), onPrev, onNext and end; the editor has no way to author onDblClick, onMouseOver, onMouseOut or onStopAudio, so edit and serialize are partial.',
	evidence: [
		ANIMATION_TIMING_DIRTY_SAVE_EVIDENCE,
		testEvidence(
			'src/core/services/animation-condition-parsing.test.ts',
			['parses onMouseOver event', 'parses onMouseOut event', 'parses onDblClick event'],
			['parse'],
		),
		testEvidence(
			'src/__tests__/integration/shape-click-trigger-edit.test.ts',
			['writes onClick conditions on the trigger shape and reloads the trigger'],
			['edit', 'serialize'],
		),
	],
});

export const OPENXML_ANIMATION_TIMING_SUPPLEMENT_COVERAGE: Readonly<
	Record<string, OpenXmlCoverageFacets>
> = overrides;
