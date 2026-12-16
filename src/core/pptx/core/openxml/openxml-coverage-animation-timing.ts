import type { OpenXmlCoverageFacets } from './openxml-coverage';
import { DIAGRAM_BUILD_DIRTY_SAVE_EVIDENCE, testEvidence } from './openxml-coverage-evidence';

const overrides: Record<string, OpenXmlCoverageFacets> = {};

function assign(ids: readonly string[], facets: OpenXmlCoverageFacets): void {
	for (const id of ids) {
		overrides[id] = facets;
	}
}

// ---------------------------------------------------------------------------
// Animation/timing: base ECMA-376 transition-effect elements + direction attrs
// ---------------------------------------------------------------------------
assign(
	[
		'presentation:element:fade',
		'presentation:element:wipe',
		'presentation:element:split',
		'presentation:element:wheel',
		'presentation:element:cut',
		'presentation:element:blinds',
		'presentation:attribute:dir',
		'presentation:attribute:spokes',
		'presentation:attribute:orient',
		'presentation:attribute:thruBlk',
	],
	{
		parse: 'native',
		preserve: 'native',
		edit: 'native',
		serialize: 'native',
		note: 'Base ECMA-376 slide-transition effect elements and their direction/spokes/orientation/through-black attributes are typed and round-trip through parse, build, and reload.',
		evidence: [
			testEvidence(
				'src/core/services/PptxSlideTransitionService.test.ts',
				[
					'parses a basic fade transition',
					'parses a wipe transition with direction',
					'parses a split transition with orientation',
					'parses a wheel transition with spokes',
					'parses thruBlk attribute',
				],
				['parse'],
			),
			testEvidence(
				'src/core/services/PptxSlideTransitionService.test.ts',
				[
					'builds a fade transition XML',
					'builds a wipe transition with direction',
					'builds a split transition with orientation',
					'builds a wheel transition with spokes',
					'builds a cut transition as default',
				],
				['edit', 'serialize'],
			),
			testEvidence(
				'src/core/services/transition-round-trip.test.ts',
				[
					'should preserve direction attribute on wipe transition',
					'should preserve spokes count on wheel transition',
					'should preserve orient on split transition',
					'should preserve thruBlk on blinds transition',
					'round-trips cut@thruBlk',
				],
				['preserve'],
			),
		],
	},
);

assign(['presentation:element:push'], {
	parse: 'native',
	preserve: 'native',
	edit: 'native',
	serialize: 'native',
	note: "Parses and survives the direct-child transition reconcile pipeline verbatim. Changing a loaded Push transition's direction, or giving a slide a new Push, writes p:push/@dir on save and it reloads as set.",
	evidence: [
		testEvidence(
			'src/__tests__/integration/push-transition-edit.test.ts',
			[
				'writes a changed direction on a loaded Push transition',
				'writes the direction of a newly added Push transition',
			],
			['edit', 'serialize'],
		),
		testEvidence(
			'src/core/services/PptxSlideTransitionService.test.ts',
			['parses a push transition'],
			['parse'],
		),
		testEvidence(
			'src/core/core/runtime/slide-transition-reconcile.test.ts',
			['strips a stale enveloped copy when a brand-new transition is written directly'],
			['preserve'],
		),
	],
});

// ---------------------------------------------------------------------------
// Animation/timing: motion path (animMotion) parameters
// ---------------------------------------------------------------------------
assign(
	[
		'presentation:element:animMotion',
		'presentation:complexType:CT_TLAnimateMotionBehavior',
		'presentation:simpleType:ST_TLAnimateMotionPathEditMode',
		'presentation:attribute:pathEditMode',
		'presentation:attribute:ptsTypes',
	],
	{
		parse: 'native',
		preserve: 'native',
		edit: 'native',
		serialize: 'native',
		note: 'Motion-path edit mode and point-type list are typed and round-trip, with a defined fallback when unset. The 66-preset motion-path catalogue itself is an application-level table, not additional schema constructs.',
		evidence: [
			testEvidence('src/core/services/animation-keyframes-round-trip.test.ts', [
				'reads @_pathEditMode and @_ptsTypes',
				'writer emits the configured pathEditMode and ptsTypes',
				'writer falls back to relative pathEditMode and empty ptsTypes when unset',
			]),
		],
	},
);

// ---------------------------------------------------------------------------
// Animation/timing: graphical-object build lists (bldLst/bldP/bldSub/bldGraphic)
// ---------------------------------------------------------------------------
assign(
	[
		'presentation:element:bldLst',
		'presentation:element:bldP',
		'presentation:element:bldGraphic',
		'presentation:element:bldAsOne',
		'presentation:element:bldSub',
		'drawing:element:bldDgm',
		'drawing:element:bldChart',
		'presentation:attribute:build',
		'presentation:attribute:grpId',
		'presentation:attribute:spid',
		'presentation:attribute:animBg',
		'presentation:attribute:bld',
	],
	{
		parse: 'native',
		preserve: 'native',
		edit: 'native',
		serialize: 'native',
		note: 'Paragraph build lists (bldP: by paragraph/word/letter) and nested graphical-object builds (bldSub wrapping a diagram or chart build) are typed and round-trip through parse and write.',
		evidence: [
			testEvidence('src/core/services/animation-target-build-helpers.test.ts', [
				'round-trips bldAsOne and unknown XML',
				'round-trips nested diagram build properties',
				'applies schema defaults to nested chart build properties',
				'attaches typed bldSub properties to native animations',
			]),
			testEvidence(
				'src/core/services/animation-write-sequence-builders.test.ts',
				[
					'builds a single bldP entry for byParagraph',
					'carries no @build for byWord (a by-word text build is p:iterate, not a bldP @build)',
					'carries no @build for byLetter (a by-letter text build is p:iterate, not a bldP @build)',
				],
				['edit', 'serialize'],
			),
			testEvidence(
				'src/core/services/native-animation-helpers.test.ts',
				['applies build level when bldLvl is specified', 'handles multiple bldP entries'],
				['parse'],
			),
		],
	},
);

assign(['presentation:element:bldDgm'], {
	parse: 'native',
	preserve: 'native',
	edit: 'passthrough',
	serialize: 'unassessed',
	note: "The top-level p:bldDgm entry (whole-diagram build, distinct from the nested a:bldDgm inside bldSub) is parsed with typed defaults and attached to the matching effects as smartArtBuild. It is not editable: no editor command or model field writes a p:bldDgm, and the surgical build-list writer (animation-timing-build-surgical.ts) only ever touches p:bldP. Edit is passthrough because a timing edit of the diagram's own effect (editNativeEffectTiming, a duration change) keeps the entry with its spid, grpId, uiExpand and bld, and the reloaded effect still carries the build. A dirty save of a native deck keeps an authored entry. Serialize stays unassessed: nothing writes the element itself. Render-side, the per-index SmartArt build reveal this entry (and the nested a:bldDgm above) drives is native: see the p:graphicEl note in openxml-coverage-animation-timing-supplement.ts for the shared diagram-reveal-descriptor.ts / e2e coverage.",
	evidence: [
		DIAGRAM_BUILD_DIRTY_SAVE_EVIDENCE,
		testEvidence(
			'src/core/services/native-animation-extended-helpers.test.ts',
			['parses single entry with spid and bld'],
			['parse'],
		),
		testEvidence(
			'src/__tests__/integration/animation-build-list-edit.test.ts',
			['keeps the whole-diagram build entry through a duration edit of the diagram effect'],
			['edit'],
		),
	],
});

// ---------------------------------------------------------------------------
// Animation/timing: per-build-level timing templates (bldP/tmplLst/tmpl)
// ---------------------------------------------------------------------------
assign(
	[
		'presentation:element:tmplLst',
		'presentation:element:tmpl',
		'presentation:complexType:CT_TLTemplate',
		'presentation:complexType:CT_TLTemplateList',
		'presentation:attribute:lvl',
	],
	{
		parse: 'native',
		preserve: 'native',
		edit: 'partial',
		serialize: 'partial',
		note: "A TEXT bldP/p:tmplLst is typed (level + preserved nested p:tnLst per p:tmpl) and attached to the matching animation as PptxTimingTemplate[]. For an editor-owned paragraph build the list is the model field PptxElementAnimation.buildTemplates, and both writer paths emit it: the full timing-tree rebuild taken when a slide has no prior p:timing (buildBuildListXml + serializeBldPTemplates), and the surgical path taken when it has one (animation-timing-build-surgical.ts reconcileBuildList, which rewrites the build's p:tmplLst from the model and removes it when the list is empty). Edit is partial, not native: a template's level and the set of templates are editable through the model (retargeting a level, adding and removing templates reload as edited), but the nested p:tnLst is an opaque subtree carried verbatim, there is no authoring UI, and the templates of an imported (deck-native) build are not exposed for editing; they ride along verbatim (a surgical update keeps them). Serialize stays partial for the same reason: the nested p:tnLst is passed through, not written from a model.",
		evidence: [
			testEvidence(
				'src/core/services/animation-timing-templates.test.ts',
				[
					'parses a single p:tmpl entry with its level and tnLst',
					'parses multiple p:tmpl entries, one per build level',
					'defaults @lvl to 0 when absent, per ST_TLLevel',
				],
				['parse'],
			),
			testEvidence(
				'src/core/services/animation-timing-templates.test.ts',
				[
					'round-trips a single-entry p:tmplLst',
					'round-trips a multi-entry p:tmplLst, preserving unmodelled attributes',
				],
				['serialize'],
			),
			testEvidence(
				'src/core/services/native-animation-helpers.test.ts',
				['attaches p:tmplLst templates from a matching bldP entry'],
				['parse'],
			),
			testEvidence(
				'src/core/services/PptxAnimationWriteService.test.ts',
				['preserves an existing p:bldLst/p:tmplLst verbatim through a surgical update'],
				['preserve'],
			),
			testEvidence(
				'src/__tests__/integration/animation-build-templates-full-rebuild.test.ts',
				[
					're-emits a preserved buildTemplates entry as p:tmplLst/p:tmpl[@lvl] with its nested p:tnLst',
				],
				['serialize'],
			),
			testEvidence(
				'src/__tests__/integration/animation-build-list-edit.test.ts',
				[
					'rewrites the build templates from the edited list and reloads them',
					'removes p:tmplLst when the edited build has no templates left',
				],
				['edit'],
			),
		],
	},
);

export const OPENXML_ANIMATION_TIMING_COVERAGE: Readonly<Record<string, OpenXmlCoverageFacets>> =
	overrides;
