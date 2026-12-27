import { styleCatalogsOf } from 'ooxml-core/docx';
import { withStyleCatalogs } from './style-catalog-state';
import { isHistoryTransaction } from 'prosemirror-history';
import { EditorState, Transaction } from 'prosemirror-state';
import { ReplaceStep } from 'prosemirror-transform';
import type {
	DocumentModel,
	Block,
	Paragraph,
	SectionProperties,
	Table,
	TextRun,
	ThemeColorReference,
} from 'ooxml-core/docx';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { Mark } from 'prosemirror-model';
import {
	computeListLabels,
	displayListLabel,
	formatNoteNumber,
	numberNotesInOrder,
} from 'ooxml-core/docx';
import { schema } from './schema';
import {
	paragraphAttrs,
	paragraphFromAttrs,
	PARAGRAPH_EAST_ASIAN_KEYS,
	PARAGRAPH_KEEP_KEYS as KEEP_KEYS,
} from 'ooxml-core/docx/ui';
import { sameJson, sameRuns } from 'ooxml-core/docx/ui';
import { appendInlineNode, runToInlineNodes, type NoteNumberLookup } from './run-adapter';
import { withTableRevision } from './table-revision-model';
import {
	convertStructuredTable,
	convertSimpleTable,
	tableControl,
	tableNode,
	tableFormattingFromNode,
	tablePropertiesFromNode,
	withoutRowlessTables,
} from './table-model-adapter';
import { withOwnIds } from './table-copy';
import { withoutEmptyRows } from './table-restructure';
import { sectionLayoutJson, sectionsFromLayout } from 'ooxml-core/docx';
import { sectionsOf } from './section-commands';
import {
	restoreSectionParts,
	sectionEndsAfter,
	sectionLayoutOf,
	sectionPartsJson,
} from 'ooxml-core/docx/ui';
import { notePartsJson, restoreNoteParts } from 'ooxml-core/docx/ui';
import { commentThreadsFromDoc } from 'ooxml-core/docx/ui';
import {
	documentInformationJson,
	readDocumentInformation,
	withBibliographySources,
} from './document-information-attr';
import {
	modelBookmarkAnchors,
	paragraphNodeWithBookmarks,
	sameBookmarkAnchors,
} from './bookmark-anchors';

type ListLabels = ReturnType<typeof computeListLabels>;

function paragraphNode(paragraph: Paragraph, labels: ListLabels, noteNumber?: NoteNumberLookup) {
	const label = labels.get(paragraph.id);
	const children = paragraph.runs.flatMap((run) => runToInlineNodes(run, noteNumber));
	return paragraphNodeWithBookmarks(paragraph, children, (bookmarkAnchors) =>
		schema.node(
			'paragraph',
			{
				...paragraphAttrs(paragraph),
				bookmarkAnchors,
				listLabelText: label ? displayListLabel(label.text, label.markerFormat?.fontFamily) : null,
				listSuffix: label?.suffix ?? null,
				listIndentLeftTwips: label?.indentLeftTwips ?? null,
				listHangingTwips: label?.hangingTwips ?? null,
				listFirstLineTwips: label?.firstLineTwips ?? null,
			},
			children,
		),
	);
}

export function modelToDoc(model: DocumentModel) {
	const labels = computeListLabels(model);
	const footnoteOrder = numberNotesInOrder(model.blocks, 'footnote');
	const endnoteOrder = numberNotesInOrder(model.blocks, 'endnote');
	const noteNumber: NoteNumberLookup = (kind, id) => {
		const number = (kind === 'footnote' ? footnoteOrder : endnoteOrder).get(id) ?? 1;
		const format =
			kind === 'footnote'
				? (model.footnoteNumFmt ?? 'decimal')
				: (model.endnoteNumFmt ?? 'lowerRoman');
		return { number, label: formatNoteNumber(number, format) };
	};
	const blocks = withoutRowlessTables(model.blocks).map((block) => {
		if (block.type === 'paragraph') return paragraphNode(block, labels, noteNumber);
		return tableNode(
			block,
			(paragraph) => paragraphNode(paragraph, labels, noteNumber),
			model.tableStyles,
			model.theme,
		);
	});
	return schema.node(
		'doc',
		{
			pageWidth: model.page.width,
			pageHeight: model.page.height,
			marginTop: model.page.marginTop,
			marginRight: model.page.marginRight,
			marginBottom: model.page.marginBottom,
			marginLeft: model.page.marginLeft,
			sections: model.sections ? sectionLayoutJson(model.sections) : null,
			sectionParts: sectionPartsJson(model.sections),
			noteParts: notePartsJson(model),
			commentThreads: JSON.stringify(model.comments ?? []),
			documentInformation: documentInformationJson(model),
			mailMerge: model.mailMerge ?? null,
			bibliographySources: model.packageInformation?.bibliography?.xml ?? null,
			styleCatalogs: styleCatalogsOf(model),
			documentTheme: model.theme ?? null,
			evenAndOddHeaders: Boolean(model.evenAndOddHeaders),
			trackChanges: Boolean(model.trackChanges),
			trackFormatting: model.trackFormatting !== false,
			trackMoves: model.trackMoves !== false,
			pageColor: model.pageColor ?? null,
			pageColorTheme: model.pageColorTheme ?? null,
			autoHyphenation: Boolean(model.autoHyphenation),
			hideSpellingErrors: Boolean(model.hideSpellingErrors),
			hideGrammaticalErrors: Boolean(model.hideGrammaticalErrors),
			footnoteNumFmt: model.footnoteNumFmt ?? null,
			endnoteNumFmt: model.endnoteNumFmt ?? null,
		},
		blocks,
	);
}

/**
 * A document with no recorded section layout (a new document nobody changed page setup on) has no
 * sections of its own, but header/footer content added since must survive: one section is
 * synthesized from the page geometry and keeps that content.
 */
function keepHeaderFooterSections(
	prior: SectionProperties[] | undefined,
	blocks: Block[],
	doc: ProseMirrorNode,
): { sections?: SectionProperties[] } {
	const source = prior?.find((section) => section.headers || section.footers);
	if (!source) return {};
	const page = {
		width: doc.attrs.pageWidth,
		height: doc.attrs.pageHeight,
		marginTop: doc.attrs.marginTop,
		marginRight: doc.attrs.marginRight,
		marginBottom: doc.attrs.marginBottom,
		marginLeft: doc.attrs.marginLeft,
	};
	const [section] = sectionsOf({ blocks, page } as DocumentModel);
	if (!section) return {};
	return {
		sections: [
			{
				...section,
				...(source.headers ? { headers: source.headers } : {}),
				...(source.footers ? { footers: source.footers } : {}),
			},
		],
	};
}

/**
 * `model` with the properties and package information of the document attribute, when the
 * transaction changed it (Inspect Document's Remove All, or its undo). Otherwise the model's own
 * fields stand, so a File > Info property edit made on the model is kept.
 */
function withDocumentInformation<T extends Partial<DocumentModel>>(
	model: T,
	value: unknown,
	previous: unknown,
): T {
	if (value === previous) return model;
	const info = readDocumentInformation(value);
	if (!info) return model;
	const { properties: _properties, packageInformation: _info, ...rest } = model;
	return { ...rest, ...info } as T;
}

/**
 * Whether a paragraph is its previous editor node again (an edit, such as a tracked deletion, can
 * rebuild a paragraph it does not change), or differs from it only by the numbers its note
 * references show. Word renumbers notes after every insertion or deletion; the numbers are not in
 * the file (only the note ids are), so the paragraph keeps its model, and with it its source.
 */
/** Whether the editor still has the page colour the model was loaded or last converted with. */
function pageColorKept(prior: DocumentModel, attrs: ProseMirrorNode['attrs']): boolean {
	return (
		(attrs.pageColor ?? null) === (prior.pageColor ?? null) &&
		JSON.stringify(attrs.pageColor ? (attrs.pageColorTheme ?? null) : null) ===
			JSON.stringify(prior.pageColor ? (prior.pageColorTheme ?? null) : null)
	);
}

function onlyNoteNumbersDiffer(node: ProseMirrorNode, previous: ProseMirrorNode): boolean {
	if (node === previous) return true;
	if (!node.sameMarkup(previous) || node.childCount !== previous.childCount) return false;
	for (let i = 0; i < node.childCount; i++) {
		const child = node.child(i),
			before = previous.child(i);
		if (child === before || child.eq(before)) continue;
		if (
			child.type.name !== 'noteReference' ||
			before.type !== child.type ||
			!Mark.sameSet(child.marks, before.marks) ||
			Object.keys(child.attrs).some(
				(key) =>
					key !== 'number' && key !== 'label' && !sameJson(child.attrs[key], before.attrs[key]),
			)
		)
			return false;
	}
	return true;
}

function convertParagraphNode(
	node: ProseMirrorNode,
	previous: Paragraph | undefined,
	nextId: () => string,
): Paragraph {
	const runs: TextRun[] = [];
	node.forEach((child) => appendInlineNode(runs, child));
	if (!runs.length) runs.push({ text: '' });
	const id = String(node.attrs.id || nextId());
	if (
		previous &&
		(previous.sourceParagraphPropertiesXml ?? null) ===
			(node.attrs.sourceParagraphPropertiesXml ?? null) &&
		(previous.restoredParagraphPropertiesXml ?? null) ===
			(node.attrs.restoredParagraphPropertiesXml ?? null) &&
		sameJson(previous.markRevision ?? null, node.attrs.markRevision ?? null) &&
		sameJson(previous.markInsertion ?? null, node.attrs.markInsertion ?? null) &&
		sameJson(previous.numberingRevision ?? null, node.attrs.numberingRevision ?? null) &&
		sameJson(previous.formatRevision ?? null, node.attrs.formatRevision ?? null) &&
		sameRuns(previous.runs, runs) &&
		previous.align === (node.attrs.align ?? undefined) &&
		previous.justification === (node.attrs.justification ?? undefined) &&
		previous.outlineLevel === (node.attrs.outlineLevel ?? undefined) &&
		previous.direction === (node.attrs.direction ?? undefined) &&
		(previous.style || '') === (node.attrs.style || '') &&
		previous.spacingBeforeTwips === (node.attrs.spacingBeforeTwips ?? undefined) &&
		previous.spacingAfterTwips === (node.attrs.spacingAfterTwips ?? undefined) &&
		previous.lineSpacingTwips === (node.attrs.lineSpacingTwips ?? undefined) &&
		previous.lineSpacingRule === (node.attrs.lineSpacingRule ?? undefined) &&
		previous.indentLeftTwips === (node.attrs.indentLeftTwips ?? undefined) &&
		previous.indentRightTwips === (node.attrs.indentRightTwips ?? undefined) &&
		previous.indentStartTwips === (node.attrs.indentStartTwips ?? undefined) &&
		previous.indentEndTwips === (node.attrs.indentEndTwips ?? undefined) &&
		previous.firstLineTwips === (node.attrs.firstLineTwips ?? undefined) &&
		previous.hangingTwips === (node.attrs.hangingTwips ?? undefined) &&
		(previous.numbering?.numId ?? null) === (node.attrs.numId ?? null) &&
		(previous.numbering ? previous.numbering.level : null) === (node.attrs.ilvl ?? null) &&
		(previous.pageBreakBefore ?? null) === node.attrs.pageBreakBefore &&
		sameJson(previous.tabStops ?? null, node.attrs.tabStops ?? null) &&
		[...KEEP_KEYS, ...PARAGRAPH_EAST_ASIAN_KEYS].every(
			(key) => (previous[key] ?? null) === (node.attrs[key] ?? null),
		) &&
		sameJson(previous.dropCap ?? null, node.attrs.dropCap ?? null) &&
		sameJson(previous.frame ?? null, node.attrs.frame ?? null) &&
		sameJson(previous.borders ?? null, node.attrs.borders ?? null) &&
		JSON.stringify(previous.percentageShading ?? null) ===
			JSON.stringify(node.attrs.percentageShading ?? null) &&
		(previous.shadingFill ?? null) === (node.attrs.shadingFill ?? null) &&
		sameJson(previous.shadingThemeFill ?? null, node.attrs.shadingThemeFill ?? null) &&
		sameJson(previous.bookmarks ?? [], node.attrs.bookmarks ?? []) &&
		sameBookmarkAnchors(previous, node, runs) &&
		sameJson(previous.permissions ?? null, node.attrs.permissions ?? null) &&
		sameJson(previous.contentControl ?? null, node.attrs.contentControl ?? null) &&
		sameJson(previous.outerContentControls ?? null, node.attrs.outerContentControls ?? null)
	)
		return previous;
	const paragraph = paragraphFromAttrs(node.attrs, id, runs);
	const anchors = modelBookmarkAnchors(node, runs, previous);
	if (anchors) paragraph.bookmarkAnchors = anchors;
	return paragraph;
}

/**
 * The editor document each model returned by `docToModel` was converted from. The fast path below
 * may only keep `prior`'s document-level fields when they were derived from `previousDoc` itself:
 * a model built elsewhere (a freshly loaded file, a File > Info edit) has not been normalised
 * from the document attributes yet, so it takes the full conversion.
 */
const convertedFrom = new WeakMap<DocumentModel, ProseMirrorNode>();

/** The checks of a shared body (`shared-body.ts`), once the collaboration code is loaded. */
let bodyChecks: typeof import('./shared-body') | undefined;
/** The checks of the theme, styles and page setup of a shared document. */
let settingChecks: typeof import('./shared-settings') | undefined;
export const checkSharedBodies = (
	checks: typeof import('./shared-body'),
	settings: typeof import('./shared-settings'),
): void => {
	bodyChecks = checks;
	settingChecks = settings;
};
/**
 * The attributes of a paragraph as the page and the ribbon may read them: a co-author's editor can
 * put values in them that are not what they should be.
 */
export const readableParagraph = (attrs: Record<string, unknown>): Record<string, unknown> =>
	bodyChecks?.soundAttributes('paragraph', attrs) ?? attrs;

/**
 * The model of `doc`. For a document that others edit too (`shared`), without the values they put
 * in it that a save would refuse.
 */
export function docToModel(
	doc: ReturnType<typeof modelToDoc>,
	prior: DocumentModel,
	previousDoc?: ProseMirrorNode,
	shared = false,
): DocumentModel {
	const sound = bodyChecks?.soundNode(doc) ?? doc;
	const before = previousDoc && (bodyChecks?.soundNode(previousDoc) ?? previousDoc);
	let model = convertDocToModel(sound, prior, before, shared ? settingChecks : undefined);
	if (shared && bodyChecks) {
		const blocks = bodyChecks.savableBody(model.blocks);
		if (blocks !== model.blocks) model = { ...model, blocks };
	}
	convertedFrom.set(model, sound);
	return model;
}

function convertDocToModel(
	doc: ReturnType<typeof modelToDoc>,
	prior: DocumentModel,
	previousDoc?: ProseMirrorNode,
	checks?: typeof import('./shared-settings'),
): DocumentModel {
	// Fast path for in-place top-level paragraph edits (typing/formatting without structural or
	// doc-attribute changes): avoids walking all blocks, nested tables, and reparsing section JSON.
	// Section layout depends only on block ids and order, which this path keeps.
	if (
		previousDoc &&
		convertedFrom.get(prior) === previousDoc &&
		doc.attrs === previousDoc.attrs &&
		doc.childCount === previousDoc.childCount &&
		doc.childCount === prior.blocks.length
	) {
		const changedIndices: number[] = [];
		let fastEligible = true;
		for (let i = 0; i < doc.childCount; i++) {
			const cur = doc.child(i);
			if (cur === previousDoc.child(i)) continue;
			const priorBlock = prior.blocks[i];
			const id = String(cur.attrs.id || '');
			if (
				cur.type.name !== 'paragraph' ||
				!priorBlock ||
				priorBlock.type !== 'paragraph' ||
				!id ||
				priorBlock.id !== id
			) {
				fastEligible = false;
				break;
			}
			changedIndices.push(i);
		}
		if (fastEligible) {
			if (changedIndices.length === 0) return prior;
			let nextId = 0;
			let anyChanged = false;
			const blocks = prior.blocks.slice();
			for (const idx of changedIndices) {
				const priorParagraph = prior.blocks[idx] as Paragraph;
				if (onlyNoteNumbersDiffer(doc.child(idx), previousDoc.child(idx))) continue;
				const updated = convertParagraphNode(
					doc.child(idx),
					priorParagraph,
					() => `p-edit-${++nextId}`,
				);
				if (updated !== priorParagraph) {
					blocks[idx] = updated;
					anyChanged = true;
				}
			}
			return anyChanged ? { ...prior, blocks } : prior;
		}
	}

	let nextId = 0;
	const previousParagraphs = new Map<string, Paragraph>();
	const priorTables = new Map<string, Table>();
	const duplicateIds = new Set<string>();
	const remember = (paragraph: Paragraph) => {
		if (previousParagraphs.has(paragraph.id)) duplicateIds.add(paragraph.id);
		previousParagraphs.set(paragraph.id, paragraph);
	};
	const rememberTable = (table: Table): void => {
		for (const row of table.rows)
			for (const cell of row) {
				cell.paragraphs.forEach(remember);
				for (const block of cell.sourceBlocks ?? [])
					if (block.type === 'table') rememberTable(block);
			}
	};
	for (const block of prior.blocks) {
		if (block.type === 'paragraph') remember(block);
		else {
			if (priorTables.has(block.id)) duplicateIds.add(block.id);
			priorTables.set(block.id, block);
			rememberTable(block);
		}
	}

	const unchanged = new WeakMap<ProseMirrorNode, Paragraph>();
	const unchangedTables = new WeakMap<ProseMirrorNode, Table>();
	const previousNodes = new Map<string, ProseMirrorNode>();
	previousDoc?.descendants((node) => {
		if (duplicateIds.has(String(node.attrs.id))) return true;
		if (node.type.name === 'paragraph') {
			const paragraph = previousParagraphs.get(String(node.attrs.id));
			if (paragraph) {
				unchanged.set(node, paragraph);
				previousNodes.set(paragraph.id, node);
			}
			return false;
		}
		if (node.type.name === 'table') {
			const table = priorTables.get(String(node.attrs.id));
			if (table) unchangedTables.set(node, table);
		}
		return true;
	});
	const convertParagraph = (node: typeof doc): Paragraph => {
		const cached = unchanged.get(node);
		if (cached) return cached;
		const id = String(node.attrs.id || '');
		const previous = id ? previousParagraphs.get(id) : undefined;
		const previousNode = previous && previousNodes.get(id);
		if (previous && previousNode && onlyNoteNumbersDiffer(node, previousNode)) return previous;
		return convertParagraphNode(node, previous, () => `p-edit-${++nextId}`);
	};

	// Ids the document already holds, read once when a copied table needs new ones.
	let docIds: Set<string> | undefined;
	const freshId = (prefix: string): string => {
		if (!docIds) {
			const ids = new Set<string>();
			doc.descendants((node) => {
				if (node.attrs.id) ids.add(String(node.attrs.id));
			});
			docIds = ids;
		}
		let id = '';
		do id = `${prefix}-edit-${++nextId}`;
		while (docIds.has(id));
		docIds.add(id);
		return id;
	};

	const convertTable = (table: ProseMirrorNode, held?: Table): Table => {
		const node = withoutEmptyRows(table);
		const id = String(node.attrs.id || `t-edit-${++nextId}`);
		// A copy has a new id; its structure comes from the table it was copied from.
		const copiedFrom = node.attrs.copiedFrom;
		const prior =
			held ??
			priorTables.get(id) ??
			(typeof copiedFrom === 'string' ? priorTables.get(copiedFrom) : undefined);
		const asParagraph = (n: unknown) => convertParagraph(n as typeof doc);
		if (
			prior &&
			(prior.structureEditable === false ||
				(node.attrs.structureEditable === false && node.attrs.restructurable))
		) {
			const table = { ...convertStructuredTable(node, prior, asParagraph, convertNested), id };
			return prior.id === id ? table : withOwnIds(table, prior, freshId);
		} else {
			const {
				style: priorStyle,
				look: _look,
				layout: _layout,
				grid: _grid,
				widthTwips: _width,
				widthPercent: _percent,
				borders: _borders,
				rightToLeft: _rightToLeft,
				alignment: _alignment,
				justification: _justification,
				indentTwips: _indent,
				structureEditable: _structureEditable,
				restructurable: _restructurable,
				...descriptors
			} = prior ?? {};
			const style =
				typeof node.attrs.tableStyleId === 'string' ? node.attrs.tableStyleId : priorStyle;
			return {
				...(prior && { ...descriptors, contentControl: undefined }),
				type: 'table',
				id,
				...(style && { style }),
				...tablePropertiesFromNode(node, prior),
				rows: convertSimpleTable(node, asParagraph, convertNested, prior),
				...tableFormattingFromNode(node),
				...(prior?.structureEditable !== undefined || node.attrs.structureEditable === false
					? { structureEditable: node.attrs.structureEditable === true }
					: {}),
				...(node.attrs.restructurable ? { restructurable: true } : {}),
				...tableControl(node, prior),
			} as Table;
		}
	};

	const convertNested = (node: ProseMirrorNode, held?: Table): Table =>
		withTableRevision(
			node,
			convertTable(node, held),
			convertTable,
			held ?? priorTables.get(String(node.attrs.id)),
		);

	const blocks: Block[] = [];
	doc.forEach((node) => {
		if (node.type.name === 'paragraph') blocks.push(convertParagraph(node as typeof doc));
		if (node.type.name === 'table') {
			const cached = unchangedTables.get(node);
			if (cached) {
				blocks.push(cached);
				return;
			}
			// What is left when each of two people took out the last column that the other left: a file
			// cannot hold rows without cells, and undoing either change brings the table back.
			if (node.children.every((row) => !row.childCount)) return;
			blocks.push(
				withTableRevision(
					node,
					convertTable(node),
					convertTable,
					priorTables.get(String(node.attrs.id)),
				),
			);
		}
	});
	// The editor document is the source of truth for section layout (so undo covers page setup).
	const {
		sections: priorSections,
		footnotes: priorFootnotes,
		endnotes: priorEndnotes,
		comments: priorComments,
		evenAndOddHeaders: _evenOdd,
		trackChanges: _trackChanges,
		trackFormatting: _trackFormatting,
		trackMoves: _trackMoves,
		pageColor: _pageColor,
		pageColorTheme: _pageColorTheme,
		pageFill: priorPageFill,
		autoHyphenation: _hyphenation,
		hideSpellingErrors: _hideSpelling,
		hideGrammaticalErrors: _hideGrammar,
		mailMerge: priorMailMerge,
		...kept
	} = prior;
	const documentInformation = previousDoc
		? withDocumentInformation(
				kept,
				doc.attrs.documentInformation,
				previousDoc.attrs.documentInformation,
			)
		: kept;
	const rest = withBibliographySources(
		documentInformation,
		doc.attrs.bibliographySources,
		prior.packageInformation?.bibliography?.part,
	);
	const attrs = checks?.soundSettings(doc.attrs, prior) ?? doc.attrs;
	const layout = typeof doc.attrs.sections === 'string' ? sectionLayoutOf(doc) : undefined;
	const readableLayout =
		layout && checks ? checks.soundSections(layout, priorSections, blocks) : layout;
	const sectionLayout = readableLayout
		? sectionsFromLayout(readableLayout, priorSections, blocks)
		: keepHeaderFooterSections(priorSections, blocks, doc).sections;
	const sections =
		typeof doc.attrs.sectionParts === 'string' && sectionLayout
			? restoreSectionParts(sectionLayout, doc.attrs.sectionParts, blocks)
			: sectionLayout;
	const threads = commentThreadsFromDoc(doc);
	const mailMerge: DocumentModel['mailMerge'] = previousDoc
		? (attrs.mailMerge ?? undefined)
		: priorMailMerge;
	return {
		...(previousDoc && previousDoc.attrs.styleCatalogs !== doc.attrs.styleCatalogs
			? withStyleCatalogs(rest, { attrs })
			: rest),
		...(threads === undefined
			? priorComments !== undefined
				? { comments: priorComments }
				: {}
			: threads.length
				? { comments: threads }
				: {}),
		...restoreNoteParts(doc.attrs.noteParts, {
			...(priorFootnotes ? { footnotes: priorFootnotes } : {}),
			...(priorEndnotes ? { endnotes: priorEndnotes } : {}),
		}),
		blocks,
		...(mailMerge && { mailMerge }),
		...(doc.attrs.evenAndOddHeaders ? { evenAndOddHeaders: true } : {}),
		trackChanges: Boolean(doc.attrs.trackChanges),
		trackFormatting: doc.attrs.trackFormatting !== false,
		trackMoves: doc.attrs.trackMoves !== false,
		...(doc.attrs.pageColor ? { pageColor: String(doc.attrs.pageColor) } : {}),
		...(doc.attrs.pageColor && doc.attrs.pageColorTheme
			? { pageColorTheme: structuredClone(doc.attrs.pageColorTheme as ThemeColorReference) }
			: {}),
		// Saving a new page colour replaces w:background, and its fill with it.
		...(priorPageFill && pageColorKept(prior, doc.attrs) ? { pageFill: priorPageFill } : {}),
		...(doc.attrs.autoHyphenation ? { autoHyphenation: true } : {}),
		...(doc.attrs.hideSpellingErrors ? { hideSpellingErrors: true } : {}),
		...(doc.attrs.hideGrammaticalErrors ? { hideGrammaticalErrors: true } : {}),
		...(sections ? { sections } : {}),
		page: {
			width: doc.attrs.pageWidth,
			height: doc.attrs.pageHeight,
			marginTop: doc.attrs.marginTop,
			marginRight: doc.attrs.marginRight,
			marginBottom: doc.attrs.marginBottom,
			marginLeft: doc.attrs.marginLeft,
		},
	};
}

function isInlineOnlyTransactions(transactions: readonly Transaction[] | undefined): boolean {
	if (!transactions || transactions.length === 0) return false;
	for (const tr of transactions) {
		for (const [index, step] of tr.steps.entries()) {
			if (!(step instanceof ReplaceStep)) return false;
			const { slice, from, to } = step;
			if (slice.openStart !== 0 || slice.openEnd !== 0) return false;
			// Without the marks between them, two paragraphs are one.
			if (from < to && !tr.docs[index]!.resolve(from).sameParent(tr.docs[index]!.resolve(to)))
				return false;
			for (let i = 0; i < slice.content.childCount; i++) {
				if (!slice.content.child(i).isInline) return false;
			}
		}
	}
	return true;
}

export function assignMissingParagraphIds(
	state: EditorState,
	transactions?: readonly Transaction[],
): Transaction | null {
	if (isInlineOnlyTransactions(transactions)) return null;
	type Found = { pos: number; attrs: ProseMirrorNode['attrs'] };
	const found = { paragraph: new Map<string, Found[]>(), table: new Map<string, Found[]>() };
	const missing: Found[] = [];
	// An undo or a redo puts back the ids that were there.
	const before = transactions?.some(isHistoryTransaction) ? undefined : transactions?.[0]?.before;
	const maps = transactions?.flatMap(({ mapping }) => mapping.maps) ?? [];
	const ends = before ? sectionEndsAfter(before, state.doc, maps) : new Map<number, string>();
	const ending = new Set(ends.values());
	const moved: (readonly [pos: number, attrs: Found['attrs']])[] = [];
	state.doc.descendants((node, pos) => {
		const kind = node.type.name;
		if (kind !== 'paragraph' && kind !== 'table') return;
		const own = String(node.attrs.id || '');
		const end = ends.get(pos);
		if (end !== undefined && end !== own) moved.push([pos, { ...node.attrs, id: end }]);
		const id = end ?? (kind === 'paragraph' && ending.has(own) ? '' : own);
		if (!id) {
			if (kind === 'paragraph') missing.push({ pos, attrs: node.attrs });
			return;
		}
		const list = found[kind].get(id);
		if (list) list.push({ pos, attrs: node.attrs });
		else found[kind].set(id, [{ pos, attrs: node.attrs }]);
	});
	const repeated = (kind: 'paragraph' | 'table') =>
		[...found[kind]].filter(([, list]) => list.length > 1);
	const paragraphs = repeated('paragraph');
	const tables = repeated('table');
	if (![missing, paragraphs, tables, moved].some(({ length }) => length)) return null;
	// A copy (Ctrl+drag, an internal paste) repeats the ids of what it copied. The node that was
	// already there keeps its id, and with it its source, wherever the copy lands; each copy gets
	// its own id, as the save refuses repeated ones. Without that history the first one keeps it.
	const keptAt = keptPositions(new Set([...paragraphs, ...tables].map(([id]) => id)), transactions);
	const copies = (list: [string, Found[]][]) =>
		list.flatMap(([id, nodes]) => {
			const keep = nodes.find((node) => node.pos === keptAt.get(id)) ?? nodes[0]!;
			return nodes.filter((node) => node !== keep);
		});
	let transaction = state.tr;
	for (const [pos, attrs] of moved) transaction = transaction.setNodeMarkup(pos, undefined, attrs);
	const rename = (items: Found[], prefix: string, taken: ReadonlyMap<string, unknown>) => {
		const used = new Set<string>();
		let next = 1;
		for (const item of items.sort((a, b) => a.pos - b.pos)) {
			let generated = '';
			do {
				generated = `${prefix}-edit-${next++}`;
			} while (taken.has(generated) || used.has(generated));
			used.add(generated);
			transaction = transaction.setNodeMarkup(item.pos, undefined, {
				...item.attrs,
				id: generated,
				// A copied table keeps where it came from, so its structure is built from that table.
				...(prefix === 't' && { copiedFrom: item.attrs.copiedFrom ?? item.attrs.id }),
			});
		}
	};
	rename([...missing, ...copies(paragraphs)], 'p', found.paragraph);
	rename(copies(tables), 't', found.table);
	return transaction.docChanged ? transaction : null;
}

/** Where each of `ids` was before `transactions`, mapped into the document they produced. */
function keptPositions(
	ids: ReadonlySet<string>,
	transactions?: readonly Transaction[],
): Map<string, number> {
	const kept = new Map<string, number>();
	const before = transactions?.[0]?.before;
	if (!before || ids.size === 0) return kept;
	before.descendants((node, pos) => {
		const id = String(node.attrs.id || '');
		if (node.type.name !== 'paragraph' && node.type.name !== 'table') return;
		if (!ids.has(id) || kept.has(id)) return;
		let mapped: number | null = pos;
		for (const tr of transactions!) {
			const result = tr.mapping.mapResult(mapped, 1);
			if (result.deletedAfter) {
				mapped = null;
				break;
			}
			mapped = result.pos;
		}
		if (mapped !== null) kept.set(id, mapped);
	});
	return kept;
}
