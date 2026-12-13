import type { OpenXmlCoverageFacets } from './openxml-coverage';
import {
	DRAWING_FILL_TEXT_DIRTY_SAVE_EVIDENCE,
	SHAPE_PROPERTIES_DIRTY_SAVE_EVIDENCE,
	TABLE_CELL_DIRTY_SAVE_EVIDENCE,
	testEvidence,
} from './openxml-coverage-evidence';

const overrides: Record<string, OpenXmlCoverageFacets> = {};

function assign(ids: readonly string[], facets: OpenXmlCoverageFacets): void {
	for (const id of ids) {
		overrides[id] = facets;
	}
}

assign(
	[
		'drawing:complexType:CT_TableStyle',
		'drawing:complexType:CT_TableStyleList',
		'drawing:complexType:CT_TableBackgroundStyle',
		'drawing:complexType:CT_TableStyleTextStyle',
		'drawing:complexType:CT_TableStyleCellStyle',
		'drawing:element:wholeTbl',
		'drawing:element:band1H',
		'drawing:element:band2H',
		'drawing:element:band1V',
		'drawing:element:band2V',
		'drawing:element:lastCol',
		'drawing:element:firstCol',
		'drawing:element:lastRow',
		'drawing:element:firstRow',
		'drawing:element:neCell',
		'drawing:element:nwCell',
		'drawing:element:seCell',
		'drawing:element:swCell',
		'drawing:element:tblBg',
		'drawing:element:tableStyleId',
	],
	{
		parse: 'native',
		preserve: 'native',
		edit: 'native',
		serialize: 'native',
		note: "All 13 CT_TableStyle sections plus tblBg resolve into per-cell styling with correct band/corner/first-row-and-column precedence; a table style id can be assigned when a table is created. Since wave 3 (W3-E), editing an existing deck-authored tableStyles.xml section IS independently modeled and written natively: table-style-save.ts's applyTableStyleEntryToNode writes fill (table-style-fill-write.ts: solidFill/noFill/gradient/pattern, an image fill left untouched since a relationship cannot be synthesised), text (table-style-text-write.ts: a:fontRef colour, bold/italic/underline), borders including both diagonals and legacy bl2tr migration (table-style-border-write.ts), cell3D bevel/material/light-rig, and a:tblBg (inline solid fill or a style-matrix fillRef with colour transform, preserving an existing effectLst) for all 4 facets (fill/text/borders/cell3D) x 13 sections. Since wave 4 (W4-E/E2) every binding's inspector also exposes an Edit style... panel over the same writer (shared table-style-editor-*.ts and table-style-map-edits.ts), with edits rendering live and persisting on save.",
		evidence: [
			testEvidence(
				'src/core/utils/table-style-resolver.test.ts',
				[
					'applies wholeTbl fill to any cell',
					'band1H for even band index (row 0)',
					'band1V for even band index (col 0)',
					'firstRow fill overrides band1H fill',
					'lastCol fill overrides band1V',
					'neCell: firstRow && lastCol corner',
				],
				['parse'],
			),
			testEvidence(
				'src/core/core/builders/table-data-parser.test.ts',
				[
					'parses table style ID from a:tblStyle/@val',
					'parses table style ID from spec-form <a:tableStyleId> child element',
				],
				['parse'],
			),
			testEvidence(
				'src/core/builders/sdk/create-from-scratch.test.ts',
				['contains ppt/tableStyles.xml'],
				['edit', 'serialize'],
			),
			testEvidence(
				'src/core/core/runtime/table-style-save.test.ts',
				[
					'writes noFill, gradient, and pattern fills',
					'writes every border side including the diagonals',
					'writes material, bevel, and light rig',
					'writes a style-matrix fillRef with a colour transform',
					"writes the scheme colour as a:tcTxStyle's own child beside a:fontRef, as PowerPoint does",
					'leaves an untouched facet byte-for-byte: a fill edit does not re-emit borders or text',
				],
				['preserve', 'edit', 'serialize'],
			),
			testEvidence(
				'src/__tests__/integration/table-styles-default-id-preserved-on-save.test.ts',
				['keeps the previously-set default GUID across a later, unrelated table-style edit'],
				['preserve', 'serialize'],
			),
		],
	},
);

assign(
	[
		'drawing:attribute:gridSpan',
		'drawing:attribute:rowSpan',
		'drawing:attribute:hMerge',
		'drawing:attribute:vMerge',
	],
	{
		parse: 'native',
		preserve: 'native',
		edit: 'native',
		serialize: 'native',
		note: 'Table cell merge state (gridSpan, rowSpan, hMerge, vMerge) parses and is recomputed on save from the current merge model, including L-shaped merge origins and continuation cells. A dirty save of a native deck writes each back as authored, and again from the saved deck.',
		evidence: [
			TABLE_CELL_DIRTY_SAVE_EVIDENCE,
			testEvidence(
				'src/core/core/builders/table-data-parser.test.ts',
				['parses gridSpan for horizontal merge', 'parses rowSpan and vMerge for vertical merge'],
				['parse'],
			),
			testEvidence(
				'src/core/core/runtime/save-table-merge-helpers.test.ts',
				[
					'should set gridSpan when > 1',
					'should handle a complex L-shape merge origin (gridSpan + rowSpan)',
					'should handle a continuation cell with both hMerge and vMerge',
				],
				['edit', 'serialize'],
			),
		],
	},
);

assign(['drawing:element:lnTlToBr', 'drawing:element:lnBlToTr'], {
	parse: 'native',
	preserve: 'native',
	edit: 'native',
	serialize: 'native',
	note: 'Table cell diagonal borders (top-left-to-bottom-right and bottom-left-to-top-right) parse and re-serialize independently, and a dirty save of a native deck writes both back as authored.',
	evidence: [
		TABLE_CELL_DIRTY_SAVE_EVIDENCE,
		testEvidence(
			'src/core/core/builders/table-cell-fill-border-helpers.test.ts',
			['applies diagonal borders'],
			['parse'],
		),
		testEvidence(
			'src/core/core/runtime/table-cell-save-helpers.test.ts',
			[
				'should serialize diagonal down border (a:lnTlToBr)',
				'should serialize diagonal up border (a:lnBlToTr)',
				'should serialize both diagonal borders',
			],
			['edit', 'serialize'],
		),
	],
});

assign(
	[
		'drawing:attribute:vert',
		'drawing:attribute:anchor',
		'drawing:attribute:anchorCtr',
		'drawing:attribute:horzOverflow',
	],
	{
		parse: 'native',
		preserve: 'native',
		edit: 'native',
		serialize: 'native',
		note: 'Table cell text direction, vertical anchor, anchor-centering, and horizontal-overflow attributes are typed and re-serialized, and a dirty save of a native deck writes them back as authored. This id is shared with other non-table usages of the same attribute name elsewhere in the manifest; the preserve evidence covers the table cell use.',
		evidence: [
			TABLE_CELL_DIRTY_SAVE_EVIDENCE,
			testEvidence(
				'src/core/core/builders/table-cell-text-style-helpers.test.ts',
				[
					"sets vAlign to middle for anchor 'ctr'",
					"sets textDirection to vert for 'vert'",
					"sets anchorCtr when '@_anchorCtr' is '1'",
					"captures horzOverflow 'clip'",
				],
				['parse'],
			),
			testEvidence(
				'src/core/core/runtime/PptxHandlerRuntimeSaveTableStyles.test.ts',
				['should set vertical alignment', 'should set text direction for vertical'],
				['edit', 'serialize'],
			),
		],
	},
);

assign(['drawing:complexType:CT_Cell3D', 'drawing:element:cell3D'], {
	parse: 'native',
	preserve: 'native',
	edit: 'partial',
	serialize: 'partial',
	note: "Cell 3-D bevel width/height/preset, material, and light-rig fields parse into a typed style, both per-cell (a:tcPr/a:cell3D) and, since issue G5, at the table-style level (a:tblStyleLst/a:tblStyle/.../a:tcStyle/a:cell3D), resolved per band by the shared cascade the same way fill and borders are. Editing a table style's section bevel writes a:tcStyle/a:cell3D (writeTableStyleSectionCell3D) and it reloads as set. A per-cell bevel is never authored, only written back as loaded on a dirty save, so edit and serialize are partial.",
	evidence: [
		DRAWING_FILL_TEXT_DIRTY_SAVE_EVIDENCE,
		testEvidence(
			'src/core/core/builders/table-cell-fill-border-helpers.test.ts',
			['parses bevel width/height/preset, material, and light rig'],
			['parse'],
		),
		testEvidence(
			'src/core/core/runtime/table-style-border-parse.test.ts',
			[
				'parses material, bevel, and light rig from a:tcStyle/a:cell3D',
				'returns undefined when a:tcStyle has no a:cell3D',
			],
			['parse'],
		),
		testEvidence(
			'src/core/core/runtime/table-style-entry-parse.test.ts',
			[
				'parses a whole-table cell3D bevel into wholeTblCell3D',
				'leaves wholeTblCell3D undefined when no section defines one',
			],
			['parse'],
		),
		testEvidence(
			'src/core/core/runtime/table-style-full-roundtrip.test.ts',
			[
				'round-trips the edited style with fill, text, corner cells, borders, cell3D, and background',
			],
			['edit', 'serialize'],
		),
	],
});

assign(['drawing:complexType:CT_RelativeRect', 'drawing:element:srcRect'], {
	parse: 'native',
	preserve: 'native',
	edit: 'native',
	serialize: 'native',
	note: 'Picture source-rect crop is a signed ST_Percentage: a negative inset (PowerPoint dragging a crop handle outward past the source bitmap) pads the image inside its frame instead of clamping to 0, matching the sibling a:fillRect handling. The sign now survives parse, the render-side clamp (fill-style.ts clampCropValue), the interactive crop-editor patch (image-adjustments.ts), and save, not just parse; srcRect is deleted when no crop values remain. A dirty save of a native deck writes a signed crop back as authored.',
	evidence: [
		SHAPE_PROPERTIES_DIRTY_SAVE_EVIDENCE,
		testEvidence(
			'src/core/core/runtime/PptxHandlerRuntimeGeometryParsing.test.ts',
			[
				'should parse crop from a:srcRect',
				'should parse partial crop from a:srcRect (only left and right)',
				'preserves the sign of a negative a:srcRect inset (issue: outward crop was clamped to 0)',
				'preserves a negative a:srcRect inset (outward crop pads the image; issue G2)',
			],
			['parse'],
		),
		testEvidence(
			'src/core/core/runtime/PptxHandlerRuntimeSaveImageEffects.test.ts',
			[
				'should delete srcRect when no crop values are set',
				'should set srcRect for valid crop values',
				'preserves a negative outward-crop inset instead of clamping to 0 (issue G2)',
				'writes a negative srcRect inset instead of dropping it (issue G2)',
			],
			['edit', 'serialize'],
		),
	],
});

assign(
	[
		'drawing:complexType:CT_StretchInfoProperties',
		'drawing:complexType:CT_TileInfoProperties',
		'drawing:element:stretch',
		'drawing:element:fillRect',
		'drawing:element:tile',
	],
	{
		parse: 'native',
		preserve: 'native',
		edit: 'partial',
		serialize: 'partial',
		note: 'Stretch fillRect (including negative insets) and tile placement parse into typed fields and are read by shared rendering. A new picture, or a shape newly filled with a picture, writes its tile (offset, scale, flip, alignment) or its stretch rectangle from those typed fields (save-picture-fill.ts) and reloads with the same values. A loaded picture or picture fill keeps its authored a:blipFill instead of being rewritten from the typed fields, so changing them there is not saved: edit and serialize are partial.',
		evidence: [
			testEvidence(
				'src/core/core/runtime/PptxHandlerRuntimeGeometryParsing.test.ts',
				[
					'maps a:stretch/a:fillRect to the fillRect placement fields, signs preserved',
					'keeps a:srcRect and a:stretch/a:fillRect as independent axes',
				],
				['parse', 'preserve'],
			),
			testEvidence(
				'src/core/core/runtime/save-picture-fill.test.ts',
				[
					'writes a tile with every attribute given',
					'writes stretch insets, negative ones included',
					'tiles a picture',
					'stretches a picture into an inset rectangle',
				],
				['edit', 'serialize'],
			),
		],
	},
);

export const OPENXML_TABLE_STYLE_PICTURE_FILL_COVERAGE: Readonly<
	Record<string, OpenXmlCoverageFacets>
> = overrides;
