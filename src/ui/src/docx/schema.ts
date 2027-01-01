import { Schema, type DOMOutputSpec } from 'prosemirror-model';
import {
	fieldMarkerNodeSpec,
	noteReferenceNodeSpec,
	rubyNodeSpec,
	pageBreakNodeSpec,
	hardBreakNodeSpec,
	commentHistoryAttributes,
	commentPointNodeSpec,
} from 'ooxml-core/docx/ui';
import {
	paragraphBoxCss,
	tableGridColumns,
	tableStyle,
	tableCellStyle,
	type ParagraphBoxGroup,
} from 'ooxml-core/docx/ui';
import { imageNodeSpec } from 'ooxml-core/docx/ui';
import { controlFromData, jsonOf, markSpecs } from 'ooxml-core/docx/ui';
import { nestedPreviewDom } from './nested-preview-dom';
import { equationNodeSpec } from './equation-schema';
import { controlsFromDom, paragraphFromDom } from './paragraph-clipboard';
import { cellFromDom, rowFromDom, tableFromDom } from './table-clipboard';
import type { ContentControl } from 'ooxml-core/docx';

export { wordHighlightColors } from 'ooxml-core/docx/ui';

/** Single line spacing as a multiple of the font size, close to Calibri's and Arial's metrics. */
export const NATURAL_LINE_HEIGHT = 1.2;

const safeCssValue = (value: unknown): string => String(value ?? '').replace(/[;{}]/g, '');
const twipsCss = (value: unknown): string | null =>
	Number.isSafeInteger(value) ? `${Number(value) / 15}px` : null;

/** A drop cap frame floats left so the next paragraph wraps around it; a margin cap hangs into the margin. */
function dropCapCss(value: unknown): string[] {
	const cap = value as { style?: string; lines?: number; distanceTwips?: number } | null;
	if (!cap || (cap.style !== 'drop' && cap.style !== 'margin')) return [];
	const lines = Number.isInteger(cap.lines) ? Number(cap.lines) : 3;
	return [
		'float:left',
		'text-indent:0',
		'margin-top:0',
		'margin-bottom:0',
		`margin-right:${twipsCss(cap.distanceTwips) ?? (cap.style === 'margin' ? '0.2em' : '4px')}`,
		...(cap.style === 'margin' ? [`margin-left:-${Math.round(lines * 12) / 10}em`] : []),
	];
}

export function paragraphStyle(attrs: Record<string, unknown>): string {
	const rtl = attrs.direction === 'rtl';
	const indentStart = twipsCss(
		attrs.indentStartTwips ?? attrs.indentLeftTwips ?? attrs.listIndentLeftTwips,
	);
	const indentEnd = twipsCss(attrs.indentEndTwips ?? attrs.indentRightTwips);
	const declarations = [
		attrs.align ? `text-align:${safeCssValue(attrs.align)}` : rtl ? null : 'text-align:left',
		attrs.direction && `direction:${safeCssValue(attrs.direction)}`,
		twipsCss(attrs.spacingBeforeTwips) && `margin-top:${twipsCss(attrs.spacingBeforeTwips)}`,
		twipsCss(attrs.spacingAfterTwips) && `margin-bottom:${twipsCss(attrs.spacingAfterTwips)}`,
		indentStart && `margin-${rtl ? 'right' : 'left'}:${indentStart}`,
		indentEnd && `margin-${rtl ? 'left' : 'right'}:${indentEnd}`,
		twipsCss(attrs.firstLineTwips ?? attrs.listFirstLineTwips) &&
			`text-indent:${twipsCss(attrs.firstLineTwips ?? attrs.listFirstLineTwips)}`,
		twipsCss(attrs.hangingTwips ?? attrs.listHangingTwips) &&
			`text-indent:-${twipsCss(attrs.hangingTwips ?? attrs.listHangingTwips)}`,
		Number.isSafeInteger(attrs.lineSpacingTwips) &&
			`line-height:${
				attrs.lineSpacingRule == null || attrs.lineSpacingRule === 'auto'
					? // Word multiplies the font's natural line height (about 1.2em), not its size.
						Math.round((Number(attrs.lineSpacingTwips) / 240) * NATURAL_LINE_HEIGHT * 1000) / 1000
					: attrs.lineSpacingRule === 'atLeast'
						? `max(${NATURAL_LINE_HEIGHT}em, ${Number(attrs.lineSpacingTwips) / 15}px)`
						: `${Number(attrs.lineSpacingTwips) / 15}px`
			}`,
		...paragraphBoxCss(
			attrs.borders,
			attrs.shadingFill,
			attrs.percentageShading,
			attrs.borderGroup as ParagraphBoxGroup | undefined,
		),
		...dropCapCss(attrs.dropCap),
	].filter(Boolean);
	return declarations.join(';');
}

/** The attributes a cell's content control draws with: its outline, title tab and arrow. */
function cellControlAttributes(control: ContentControl): Record<string, string> {
	return {
		'data-sdt': jsonOf(control) ?? '',
		'data-sdt-cell': String(control.id ?? ''),
		'data-sdt-kind': String(control.kind ?? 'richText'),
		...(control.alias && control.appearance !== 'tags'
			? { 'data-sdt-title': String(control.alias) }
			: {}),
		...(control.showingPlaceholder ? { 'data-sdt-placeholder': '1' } : {}),
		...(control.lock ? { 'data-sdt-lock': String(control.lock) } : {}),
	};
}

/** The content control a copied cell carries (`data-sdt`), as an inline control's span does. */
function cellAttrsFromDom(element: HTMLElement | string) {
	const control =
		typeof element === 'string' ? undefined : controlFromData(element.dataset.sdt, 'cell');
	return { ...cellFromDom(element), ...(control && { contentControl: control }) };
}

export const schema = new Schema({
	nodes: {
		doc: {
			content: 'block+',
			attrs: {
				pageWidth: { default: 816 },
				pageHeight: { default: 1056 },
				marginTop: { default: 96 },
				marginRight: { default: 96 },
				marginBottom: { default: 96 },
				marginLeft: { default: 96 },
				/** Footnote/endnote number formats (`w:numFmt`), for reference labels. */
				evenAndOddHeaders: { default: false },
				/** Document-wide revision recording (`w:trackRevisions`). */
				trackChanges: { default: false },
				trackFormatting: { default: true },
				trackMoves: { default: true },
				/** Page colour (`w:background`) as hex without `#`. */
				pageColor: { default: null },
				pageColorTheme: { default: null },
				/** `w:autoHyphenation` from settings.xml. */
				autoHyphenation: { default: false },
				/** `w:hideSpellingErrors` and `w:hideGrammaticalErrors` from settings.xml. */
				hideSpellingErrors: { default: false },
				hideGrammaticalErrors: { default: false },
				footnoteNumFmt: { default: null },
				endnoteNumFmt: { default: null },
				/** Section layout (no header/footer content) as JSON, so page setup is undoable. */
				sections: { default: null },
				sectionParts: { default: null },
				noteParts: { default: null },
				/** Document properties and package information as JSON (`document-information-attr.ts`). */
				documentInformation: { default: null },
				mailMerge: { default: null },
				bibliographySources: { default: null },
				styleCatalogs: { default: null },
				documentTheme: { default: null },
				...commentHistoryAttributes,
			},
		},
		paragraph: {
			content: 'inline*',
			group: 'block',
			attrs: {
				markRevision: { default: null },
				markInsertion: { default: null },
				/** A legacy list-number change (`w:numPr/w:numberingChange`), kept until resolved. */
				numberingRevision: { default: null },
				formatRevision: { default: null },
				restoredParagraphPropertiesXml: { default: null },
				sourceParagraphPropertiesXml: { default: null },
				justification: { default: null },
				outlineLevel: { default: null },
				align: { default: null },
				direction: { default: null },
				id: { default: '' },
				style: { default: '' },
				spacingBeforeTwips: { default: null },
				spacingAfterTwips: { default: null },
				lineSpacingTwips: { default: null },
				lineSpacingRule: { default: null },
				indentLeftTwips: { default: null },
				indentRightTwips: { default: null },
				indentStartTwips: { default: null },
				indentEndTwips: { default: null },
				firstLineTwips: { default: null },
				hangingTwips: { default: null },
				numId: { default: null },
				ilvl: { default: null },
				listLabelText: { default: null },
				listSuffix: { default: null },
				listIndentLeftTwips: { default: null },
				listHangingTwips: { default: null },
				listFirstLineTwips: { default: null },
				pageBreakBefore: { default: null },
				/** Pagination toggles (true, false = explicitly off, null = unset); no editor controls yet. */
				keepNext: { default: null },
				keepLines: { default: null },
				widowControl: { default: null },
				contextualSpacing: { default: null },
				suppressLineNumbers: { default: null },
				/** East Asian typography toggles (`w:kinsoku`...): true, false or null = no element; read-only. */
				kinsoku: { default: null },
				wordWrap: { default: null },
				autoSpaceDE: { default: null },
				autoSpaceDN: { default: null },
				overflowPunct: { default: null },
				snapToGrid: { default: null },
				/** `w:framePr` drop cap: `{ style, lines }` on the frame paragraph holding the initial. */
				dropCap: { default: null },
				frame: { default: null },
				/** `w:pBdr` (object) and shading fill; read-only, drawn around the paragraph. */
				borders: { default: null },
				shadingFill: { default: null },
				/** `w:shd/@w:themeFill` (+ tint/shade) as an object; drawn in the document theme. */
				shadingThemeFill: { default: null },
				percentageShading: { default: null },
				/** Custom tab stops (`w:tabs`) as an array; kept for saving, not rendered at their positions. */
				tabStops: { default: null },
				/** Bookmark names starting in this paragraph, kept in step with `bookmarkAnchors`. */
				bookmarks: { default: [] },
				/** Bookmark edges in this paragraph at editor offsets (bookmark-anchors.ts). */
				bookmarkAnchors: { default: null },
				/** Editable ranges (`w:permStart`/`w:permEnd`) in this paragraph; read-only. */
				permissions: { default: null },
				/** Block-level content control (`w:sdt`) around this paragraph, as an object. */
				contentControl: { default: null },
				/** The block controls around `contentControl` (a repeating section, a group). */
				outerContentControls: { default: null },
			},
			parseDOM: [
				{
					tag: 'p',
					getAttrs: (el) => ({
						align: (el as HTMLElement).style.textAlign || null,
						direction: (el as HTMLElement).dir || (el as HTMLElement).style.direction || null,
						id: (el as HTMLElement).dataset.id || '',
						// Set by the Word clipboard reader to a style the document defines.
						style: (el as HTMLElement).dataset.docxParagraphStyle || '',
						spacingBeforeTwips: null,
						spacingAfterTwips: null,
						lineSpacingTwips: null,
						lineSpacingRule: null,
						indentLeftTwips: null,
						indentRightTwips: null,
						indentStartTwips: null,
						indentEndTwips: null,
						firstLineTwips: null,
						hangingTwips: null,
						numId: (el as HTMLElement).dataset.numId
							? Number((el as HTMLElement).dataset.numId)
							: null,
						ilvl: (el as HTMLElement).dataset.ilvl
							? Number((el as HTMLElement).dataset.ilvl)
							: null,
						listLabelText: null,
						listSuffix: null,
						listIndentLeftTwips: null,
						listHangingTwips: null,
						listFirstLineTwips: null,
						pageBreakBefore:
							(el as HTMLElement).dataset.pageBreakBefore == null
								? null
								: (el as HTMLElement).dataset.pageBreakBefore === 'true',
						tabStops: null,
						bookmarks: (el as HTMLElement).dataset.bookmarks
							? (el as HTMLElement).dataset.bookmarks!.split(',')
							: [],
						...paragraphFromDom(el as HTMLElement),
						...controlsFromDom(el as HTMLElement),
					}),
				},
			],
			toDOM: (node) => [
				'p',
				{
					style: paragraphStyle(node.attrs),
					dir: node.attrs.direction || null,
					'data-id': node.attrs.id,
					...(node.attrs.numId != null ? { 'data-num-id': String(node.attrs.numId) } : {}),
					...(node.attrs.ilvl != null ? { 'data-ilvl': String(node.attrs.ilvl) } : {}),
					...(node.attrs.listLabelText != null
						? {
								'data-list-label': `${safeCssValue(String(node.attrs.listLabelText))}${node.attrs.listSuffix === 'space' ? ' ' : node.attrs.listSuffix === 'none' ? '' : '\t'}`,
							}
						: {}),
					...(node.attrs.pageBreakBefore != null
						? { 'data-page-break-before': String(node.attrs.pageBreakBefore) }
						: {}),
					...(node.attrs.contentControl
						? {
								'data-sdt-block': String(node.attrs.contentControl.id ?? ''),
								'data-sdt-kind': String(node.attrs.contentControl.kind ?? 'richText'),
								...(node.attrs.contentControl.alias &&
								node.attrs.contentControl.appearance !== 'tags'
									? { 'data-sdt-title': String(node.attrs.contentControl.alias) }
									: {}),
								...(node.attrs.contentControl.lock
									? { 'data-sdt-lock': String(node.attrs.contentControl.lock) }
									: {}),
							}
						: {}),
					...(Array.isArray(node.attrs.bookmarks) && node.attrs.bookmarks.length
						? { 'data-bookmarks': node.attrs.bookmarks.join(',') }
						: {}),
				},
				0,
			],
		},
		text: { group: 'inline' },
		hardBreak: hardBreakNodeSpec,
		pageBreak: pageBreakNodeSpec,
		noteReference: noteReferenceNodeSpec,
		fieldMarker: fieldMarkerNodeSpec,
		commentPoint: commentPointNodeSpec,
		image: imageNodeSpec,
		equation: equationNodeSpec,
		ruby: rubyNodeSpec,
		table: {
			// Concurrent row deletions can leave no rows. Rejecting that state makes
			// y-prosemirror delete the table itself, so neither author can undo.
			content: 'tableRow*',
			group: 'block',
			attrs: {
				id: { default: '' },
				tableStyleId: { default: null },
				tablePropertiesKnown: { default: false },
				tableLook: { default: null },
				tableLayout: { default: null },
				starterGrid: { default: false },
				structureEditable: { default: true },
				/** Merged or nested table whose rows, columns and cells the structure commands can edit. */
				restructurable: { default: false },
				/** The table's `w:tblGrid` widths as JSON, kept so column edits reach the model. */
				grid: { default: null },
				layout: { default: null },
				widthTwips: { default: null },
				widthPercent: { default: null },
				/** `w:bidiVisual`; null in a document of an older editor. `alignment` is logical. */
				rightToLeft: { default: null },
				alignment: { default: null },
				indentTwips: { default: null },
				/** The alignment and indent the table style gives: display only, never written back. */
				styleAlignment: { default: null },
				styleIndentTwips: { default: null },
				layoutGrid: { default: null },
				/** The table's own `w:tblCellSpacing` (see `cellSpacingAttribute`); null in a document of an older editor. */
				cellSpacing: { default: null },
				/** The cell spacing in effect with what shows between the cells: display only. */
				cellSpacingView: { default: null },
				borders: { default: null },
				/** Default cell margins (`w:tblCellMar`) as JSON. */
				cellMargins: { default: null },
				/**
				 * The margins a side takes when the table sets none (its style chain, then the default
				 * table style) as JSON. Shown by the dialogs; never written back.
				 */
				inheritedCellMargins: { default: null },
				/** The block-level content control around the table (`w:sdt` around `w:tbl`). */
				contentControl: { default: null },
				/** The controls around `contentControl`; null in a document of an older editor. */
				outerContentControls: { default: null },
				/** The table's tracked property change ("Formatted Table"), see `TablePropertyRevision`. */
				propertyRevision: { default: null },
				/**
				 * The id of the table a copy (Ctrl+drag, an internal paste) was made from: the copy takes
				 * a new id, and the model adapter builds it from that table's structure (merges, nested
				 * tables), not from its visible cells alone. Never written to the document.
				 */
				copiedFrom: { default: null },
			},
			parseDOM: [
				{ tag: 'table', getAttrs: (el) => ({ ...tableFromDom(el), ...controlsFromDom(el) }) },
			],
			toDOM: (node) => {
				// Columns come from the table grid, as in Word and Print Layout, not from cell widths.
				let columns = 0;
				node.firstChild?.forEach((cell) => (columns += Number(cell.attrs.colspan) || 1));
				const grid =
					node.attrs.tableLayout === 'autofit' ? null : tableGridColumns(node.attrs, columns);
				const colgroup: DOMOutputSpec[] = grid
					? [['colgroup', ...grid.map((width) => ['col', { style: `width:${width}px` }])]]
					: [];
				const revision = node.attrs.propertyRevision as { author?: string } | null;
				return [
					'table',
					{
						...(node.attrs.rightToLeft && { dir: 'rtl' }),
						style: tableStyle(node.attrs),
						...(revision && {
							class: 'dve-revision-table',
							'data-revision-author': revision.author ?? '',
						}),
					},
					...colgroup,
					['tbody', 0],
				];
			},
		},
		tableRow: {
			// A row whose cells all continue vertical merges from above holds no cell of its own.
			content: 'tableCell*',
			/** Row formatting travels with the row during structural edits and undo. */
			attrs: { heightPx: { default: null }, properties: { default: null } },
			parseDOM: [{ tag: 'tr', getAttrs: rowFromDom }],
			toDOM: (node) => [
				'tr',
				Number.isFinite(node.attrs.heightPx) ? { style: `height:${node.attrs.heightPx}px` } : {},
				0,
			],
		},
		tableCell: {
			content: '(paragraph | table | nestedTablePreview)+',
			attrs: {
				/** First paragraph id in the source cell; reconciles edits back without relying on colspan/rowspan. */
				sourceCellKey: { default: '' },
				/** For cells of a row added in a Yjs room, the source cell naming this column. */
				sharedColumn: { default: null },
				/** The room kept this blank for late edits when its source row was removed. */
				sharedOmitted: { default: null },
				colspan: { default: 1 },
				rowspan: { default: 1 },
				/** First-paragraph ids (JSON) of the continuation cells a vertical merge has below this cell. */
				continueKeys: { default: null },
				widthTwips: { default: null },
				widthPercent: { default: null },
				verticalAlign: { default: null },
				textDirection: { default: null },
				shadingFill: { default: null },
				borders: { default: null },
				/** The cell's own `w:tcBorders` as JSON (`borders` above is the resolved display). */
				directBorders: { default: null },
				directShadingFill: { default: null },
				/** The theme reference of a fill picked from Theme Colors (`w:themeFill`), as an object. */
				directShadingThemeFill: { default: null },
				shadingEdited: { default: false },
				/** Direct cell margins (`w:tcMar`) in twips as JSON; missing sides inherit table defaults. */
				margins: { default: null },
				/** The cell of a right-to-left table, which draws its sides mirrored: display only. */
				mirrored: { default: false },
				/** The table style's `w:vAlign` and `w:tcMar` for this cell: display only. */
				styleVerticalAlign: { default: null },
				styleMargins: { default: null },
				/** The content control around the cell (`w:tr > w:sdt > w:tc`), as the model reads it. */
				contentControl: { default: null },
				/** The cell's tracked insertion, deletion or merge (`w:cellIns`, `w:cellDel`, `w:cellMerge`). */
				cellRevision: { default: null },
			},
			parseDOM: ['td', 'th'].map((tag) => ({ tag, getAttrs: cellAttrsFromDom })),
			toDOM: (node) => [
				'td',
				{
					colspan: String(node.attrs.colspan || 1),
					rowspan: String(node.attrs.rowspan || 1),
					style: tableCellStyle(node.attrs),
					'data-text-direction': node.attrs.textDirection,
					...(node.attrs.contentControl ? cellControlAttributes(node.attrs.contentControl) : {}),
					...(node.attrs.cellRevision && {
						'data-cell-revision': (node.attrs.cellRevision as { kind: string }).kind,
					}),
				},
				0,
			],
		},
		/** Text-only preview for a nested table with no parsed source blocks (hand-built models). */
		nestedTablePreview: {
			atom: true,
			selectable: false,
			attrs: { rowsJson: { default: '[]' } },
			toDOM: (node) => nestedPreviewDom(String(node.attrs.rowsJson)),
		},
	},
	marks: markSpecs,
});
