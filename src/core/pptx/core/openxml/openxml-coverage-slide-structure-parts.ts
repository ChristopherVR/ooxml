import type { OpenXmlCoverageFacets } from './openxml-coverage';
import { PLACEHOLDER_SHOW_DIRTY_SAVE_EVIDENCE, testEvidence } from './openxml-coverage-evidence';

const overrides: Record<string, OpenXmlCoverageFacets> = {};

function assign(ids: readonly string[], facets: OpenXmlCoverageFacets): void {
	for (const id of ids) {
		overrides[id] = facets;
	}
}

assign(['presentation:element:contentPart'], {
	parse: 'native',
	preserve: 'native',
	edit: 'native',
	serialize: 'native',
	note: 'Ink `p:contentPart` references round-trip as a direct spTree child, and their referenced InkML payload decodes into typed stroke data.',
	evidence: [
		testEvidence('src/__tests__/integration/contentpart-save-roundtrip.test.ts', [
			'round-trips contentPart as a direct child of spTree (not inside p:sp)',
		]),
		testEvidence(
			'../drawingml/inkml/inkml-content-part.test.ts',
			['decodes a raw traceFormat/trace part into an SVG M..L.. path'],
			['parse'],
		),
	],
});

assign(['presentation:element:spTree'], {
	parse: 'native',
	preserve: 'native',
	edit: 'native',
	serialize: 'native',
	note: 'The shape-tree container preserves authored child document order (mixed shapes, groups, connectors, frames, ink) through an edit-and-save cycle.',
	evidence: [
		testEvidence('src/core/core/runtime/template-sp-tree-order.test.ts', [
			'preserves the spTree child sequence through a no-edit save',
		]),
		testEvidence('src/__tests__/integration/save-invariants.test.ts', [
			'preserves the exact child sequence of every p:spTree',
		]),
		testEvidence(
			'src/__tests__/integration/contentpart-save-roundtrip.test.ts',
			['round-trips contentPart as a direct child of spTree (not inside p:sp)'],
			['parse', 'edit'],
		),
	],
});

assign(['presentation:element:grpSp', 'presentation:element:grpSpPr'], {
	parse: 'native',
	preserve: 'native',
	edit: 'native',
	serialize: 'native',
	note: 'Shape groups, including nested groups on a template layout, can be moved, retyped, and written back while keeping their children in document order.',
	evidence: [
		testEvidence('src/__tests__/integration/template-group-editing-roundtrip.test.ts', [
			'writes a moved + retyped layout group back into the layout part',
			'keeps the group children in document order across the write-back',
		]),
	],
});

assign(['presentation:element:cxnSp'], {
	parse: 'native',
	preserve: 'native',
	edit: 'partial',
	serialize: 'native',
	note: 'Connector shapes are typed on parse (shape/type detection) and keep their position in document order across a save. Endpoint edits keep the remaining bindings after save and reopen; broader connector edits are not certified here.',
	evidence: [
		testEvidence(
			'src/core/core/builders/connector-parser.test.ts',
			['parses straightConnector1 as connector type'],
			['parse'],
		),
		testEvidence(
			'src/__tests__/integration/save-invariants.test.ts',
			['preserves the exact child sequence of every p:spTree'],
			['preserve', 'serialize'],
		),
		testEvidence(
			'src/__tests__/integration/connector-endpoint-edit-roundtrip.test.ts',
			['detaches the moved end without changing a new binding or a different connector'],
			['edit'],
		),
	],
});

assign(['presentation:element:graphicFrame'], {
	parse: 'native',
	preserve: 'native',
	edit: 'partial',
	serialize: 'native',
	note: "Graphic frames (tables, charts, OLE, SmartArt) are typed on parse and keep document order across a save; edit is assessed for its lock sub-feature (`graphicFrameLocks`) and, since wave 3 (W3-H), for `name`/`shapeId`: p:nvGraphicFramePr/p:cNvPr's `@name`/`@id` are now parsed onto the frame (PptxGraphicFrameParser.ts), so renaming a chart/table/SmartArt/OLE frame through the model survives a save and reload instead of reverting to the file's original name on reopen. Not assessed for general frame-CONTENT editing (that is covered by the table/chart/SmartArt-specific manifest entries). Since wave 4, `p:nvGraphicFramePr/p:cNvPr`'s `@descr`/`@title` (the frame's alt text) also has a save-side writer (`applyGraphicFrameAltTextToCnvPr` in `PptxHandlerRuntimeSaveElementWriter.ts`), closing the old parse-only gap for table/chart/SmartArt/OLE/media frames; the MCP `update_element`/`update_element_style` tools accept `altText` for the same six element kinds (`applyElementAltText`, `packages/tools/src/tools/style-tools.ts`). A plain shape or text box still has no `altText` field on its core type at all (see limitations).",
	evidence: [
		testEvidence(
			'src/core/core/builders/PptxGraphicFrameParser.test.ts',
			['detects OLE graphic frames by URI'],
			['parse'],
		),
		testEvidence(
			'src/__tests__/integration/save-invariants.test.ts',
			['preserves the exact child sequence of every p:spTree'],
			['preserve', 'serialize'],
		),
		testEvidence(
			'src/__tests__/integration/graphic-frame-locks-roundtrip.test.ts',
			[
				'persists a lock added to a chart through the model',
				'moves, resizes, and renames a graphic frame through the model',
			],
			['edit'],
		),
		testEvidence(
			'src/__tests__/integration/graphic-frame-alt-text-roundtrip.test.ts',
			[
				'parses altText and title from a table graphic frame',
				'round-trips an edit to altText/title on a table through save -> reload',
				'clears altText when set to an empty string',
				'leaves altText/title untouched when the model has no opinion (undefined)',
				'round-trips altText/title set on a chart element built via the SDK',
			],
			['parse', 'edit', 'serialize'],
		),
	],
});

assign(
	[
		'presentation:element:hf',
		'presentation:complexType:CT_HeaderFooter',
		'presentation:attribute:hdr',
		'presentation:attribute:ftr',
		'presentation:attribute:dt',
		'presentation:attribute:sldNum',
	],
	{
		parse: 'native',
		preserve: 'native',
		edit: 'native',
		serialize: 'native',
		note: 'Header/footer visibility flags drive real placeholder inheritance (footer/date/slide-number type-matched master fallback), and an edited footer is written back as a per-slide override while an untouched one stays empty.',
		evidence: [
			testEvidence('src/core/core/runtime/placeholder-text-inheritance.test.ts', [
				'keeps the empty ftr placeholder and resolves the master footer onto it',
				'resolves date and slide-number transforms through the type-matched master placeholder',
				'writes a per-slide override once the footer text is actually edited',
			]),
		],
	},
);

assign(
	[
		'presentation:element:ph',
		'presentation:complexType:CT_Placeholder',
		'presentation:attribute:idx',
	],
	{
		parse: 'native',
		preserve: 'native',
		edit: 'partial',
		serialize: 'partial',
		note: '`p:ph`/@idx-driven inheritance matching (idx primary, type secondary) is typed and tested. Adding a placeholder to a slide (SlideBuilder.addPlaceholder) writes a p:ph with its type and idx, and it reloads with the same placeholder type; orient, sz and hasCustomPrompt are never authored, only kept, so edit and serialize are partial. A dirty save of a native deck writes type, idx, orient, sz and hasCustomPrompt back as authored.',
		evidence: [
			PLACEHOLDER_SHOW_DIRTY_SAVE_EVIDENCE,
			testEvidence(
				'src/core/core/runtime/PptxHandlerRuntimePlaceholderLookup.test.ts',
				[
					'should extract idx from p:ph',
					'should extract all fields from p:ph',
					'should match by idx when both have idx',
					'should not match when idx matches but type differs',
				],
				['parse'],
			),
			testEvidence(
				'src/core/builders/sdk/SlideBuilder-placeholder.test.ts',
				[
					'inherits %s / %s without authoring overrides',
					'targets both content indices and preserves explicit rich text only',
				],
				['edit', 'serialize'],
			),
		],
	},
);

assign(['presentation:simpleType:ST_PlaceholderType'], {
	parse: 'native',
	preserve: 'native',
	edit: 'partial',
	serialize: 'partial',
	note: 'All 16 spec placeholder types plus extended values are validated and normalised on parse. A dirty save of a native deck writes title, body and sldNum placeholders back with their type. Adding a placeholder to a slide writes ctrTitle, subTitle, title, body, dt, ftr or sldNum and reloads with the same type; the other types are never authored, so edit and serialize are partial.',
	evidence: [
		PLACEHOLDER_SHOW_DIRTY_SAVE_EVIDENCE,
		testEvidence(
			'src/core/utils/placeholder-validation.test.ts',
			[
				'returns true for core OOXML placeholder types',
				'returns true for extended placeholder types',
				'returns false for invalid placeholder types',
			],
			['parse'],
		),
		testEvidence(
			'src/core/builders/sdk/SlideBuilder-placeholder.test.ts',
			[
				'inherits %s / %s without authoring overrides',
				'targets both content indices and preserves explicit rich text only',
			],
			['edit', 'serialize'],
		),
	],
});

assign(['presentation:element:sldLayoutIdLst', 'presentation:element:sldLayoutId'], {
	parse: 'native',
	preserve: 'native',
	edit: 'native',
	serialize: 'native',
	note: "Layout ordering follows `p:sldLayoutIdLst`/`p:sldLayoutId` rather than raw relationship order, including the single-entry (non-array) XML shape. Renaming an existing master keeps its ordered layout IDs and relationship targets on save and reopen. Inserting or duplicating a layout writes a new p:sldLayoutId, unique among the package's master and layout ids, and deleting one removes its entry from the list.",
	evidence: [
		testEvidence(
			'src/__tests__/integration/master-layout-order-roundtrip.test.ts',
			['keeps ordered layout ids and targets when renaming their master'],
			['preserve'],
		),
		testEvidence(
			'src/core/utils/slide-layout-order.test.ts',
			[
				'follows p:sldLayoutIdLst rather than relationship order',
				'appends layouts no sldLayoutId points at',
				'handles a single sldLayoutId parsed as an object rather than an array',
			],
			['parse'],
		),
		testEvidence(
			'src/core/builders/sdk/master-layout-crud.test.ts',
			[
				'removes an unused layout and prunes sldLayoutIdLst',
				'keeps every master and layout id unique through inserts and duplicates, so slides still paste',
			],
			['edit', 'serialize'],
		),
	],
});

export const OPENXML_SLIDE_STRUCTURE_PARTS_COVERAGE: Readonly<
	Record<string, OpenXmlCoverageFacets>
> = overrides;
