import type { DocumentModel, InlineImage, Paragraph, Revision, TableCell, TextRun } from '../model';
import type { TableStyleDefinition } from '../table-model';
import type { CompareGranularity, CompareSummary, UncomparedDocumentPart } from './types';
import type { DrawingSource } from './drawing-source';
import { priorParagraphProperties } from './paragraph-format';

export type ChangeKind =
	| 'insert'
	| 'delete'
	| 'cellInsert'
	| 'cellDelete'
	| 'formatChange'
	| 'paragraphChange'
	| 'sectionChange'
	| 'tableChange'
	| 'rowChange'
	| 'cellChange';

/** What a combination of two reviewed copies needs beyond a comparison, and what it counts. */
export interface CombineState {
	/** Whose formatting stays where both copies changed it. */
	formatting: 'original' | 'revised';
	/** Places where both copies inserted different text, or formatted the same text differently. */
	conflicts: { text: number; formatting: number };
	/** Text one copy moved away and the other deleted, with that deletion (`combine/moved.ts`). */
	deletedMoves: Map<TextRun, Revision>;
	/** The original's moves that take text the revised copy moves elsewhere, by both names. */
	overlappingMoves: Map<string, string>;
}

/** Shared state of one comparison: options, the revision factory and what it reports. */
export interface CompareContext {
	granularity: CompareGranularity;
	/** Revised paragraphs never aligned with the original: they show inserted with their runs kept. */
	whole: ReadonlySet<string>;
	compareFormatting: boolean;
	/** Whether text inside matched text boxes is compared (Word's `CompareTextboxes`). */
	compareTextBoxes: boolean;
	/** Set when two reviewed copies are combined: each input's tracked changes stay in the result. */
	combine?: CombineState;
	/** A new revision with a provisional id; saving numbers it with the document's allocator. */
	revision(kind: ChangeKind, previousPropertiesXml?: string): Revision;
	/** A new block id, for content carried over from the original. */
	blockId(): string;
	/** The original paragraph behind each result paragraph whose mark the result shows deleted. */
	deletedParagraphs: Map<string, Paragraph>;
	/** Paragraphs of the original whose mark matched one of the revised: original id to revised id. */
	pairedMarks: Map<string, string>;
	paragraphFormat(before: Paragraph, after: Paragraph): Revision | undefined;
	omitted: Set<UncomparedDocumentPart>;
	/** Number of unchanged drawing anchors whose inner stories were compared. */
	textBoxesMatched: number;
	/** The result ids of original comments anchored on a run of the original (thread included). */
	importComments(ids: readonly string[] | undefined): string[];
	/** A drawing of the original as written there (its relationships copied), when it can be carried. */
	sourceImage(image: InlineImage): InlineImage | undefined;
	/** A run of the original as deleted text in the revised package, or undefined to drop it. */
	importRun(run: TextRun): TextRun | undefined;
	/** The properties of an original paragraph whose deleted mark the result shows. */
	importParagraph(paragraph: Paragraph): Paragraph;
	/** The properties of an original table cell shown in a deleted row. */
	importCell(cell: TableCell): TableCell;
	/** The paragraph-id layout of a table in the revised package as saved, before acceptance. */
	sourceLayout(tableId: string): string | undefined;
	/**
	 * The style id when the revised package defines it, or when the original does: that definition
	 * (and the styles it is based on) then joins the result's styles ({@link importedTableStyles}).
	 */
	tableStyle(style: string | undefined): string | undefined;
	/** Table styles of the original the result must define. */
	importedTableStyles: Map<string, TableStyleDefinition>;
	summary: CompareSummary;
	warn(message: string): void;
}

export interface ContextOptions {
	author: string;
	date: string;
	granularity: CompareGranularity;
	compareFormatting: boolean;
	compareTextBoxes: boolean;
	/** The revised document: its catalogs decide which original styles and lists can be kept. */
	revised: DocumentModel;
	original: DocumentModel;
	importCommentAnchor(id: string): string | undefined;
	canImportNote(reference: NonNullable<TextRun['noteReference']>): boolean;
	/** The run XML of drawings of the original that a deletion may carry over as written. */
	drawingSources?: ReadonlyMap<InlineImage, DrawingSource>;
	/** Table layouts of the revised package as loaded (`tableLayout`), keyed by table id. */
	sourceLayouts: ReadonlyMap<string, string>;
	whole: ReadonlySet<string>;
	warnings: string[];
	combine?: CombineState | undefined;
}

/** Word's revision date form: seconds, no fraction (`2026-11-15T07:26:00Z`). */
export function revisionDate(date: string | Date | undefined): string {
	const value = date === undefined ? new Date() : typeof date === 'string' ? new Date(date) : date;
	if (Number.isNaN(value.getTime())) throw new Error(`Invalid revision date: ${String(date)}`);
	return value.toISOString().replace(/\.\d{3}Z$/, 'Z');
}

export function createContext(options: ContextOptions): CompareContext {
	let revisions = 0;
	let blocks = 0;
	const { revised } = options;
	const warnings = new Set<string>();
	const warn = (message: string) => {
		if (warnings.has(message)) return;
		warnings.add(message);
		options.warnings.push(message);
	};
	const characterStyles = revised.characterStyles?.styles ?? {};
	const paragraphStyles = revised.paragraphStyles?.styles ?? {};
	const tableStyles = revised.tableStyles?.styles ?? {};
	const nums = revised.numberingCatalog?.nums ?? {};
	const importComments = (ids: readonly string[] | undefined) =>
		(ids ?? []).flatMap((id) => {
			const imported = options.importCommentAnchor(id);
			return imported === undefined ? [] : [imported];
		});
	const summary: CompareSummary = { insertions: 0, deletions: 0, formatChanges: 0 };
	const omitted = new Set<UncomparedDocumentPart>();
	const importedTableStyles = new Map<string, TableStyleDefinition>();
	const revisionFor = (kind: ChangeKind, previous?: string): Revision => {
		if (kind === 'insert' || kind === 'cellInsert') summary.insertions++;
		else if (kind === 'delete' || kind === 'cellDelete') summary.deletions++;
		else summary.formatChanges++;
		return {
			kind,
			author: options.author,
			date: options.date,
			id: 'compare-' + ++revisions,
			...(previous !== undefined
				? kind === 'paragraphChange'
					? { previousParagraphPropertiesXml: previous }
					: { previousRunPropertiesXml: previous }
				: {}),
		};
	};
	const sourceImage = (image: InlineImage): InlineImage | undefined => {
		const source = options.drawingSources?.get(image);
		return source && { ...image, sourceXml: source.xml, sourceRelationships: source.relationships };
	};
	return {
		granularity: options.granularity,
		whole: options.whole,
		compareFormatting: options.compareFormatting,
		compareTextBoxes: options.compareTextBoxes,
		...(options.combine && { combine: options.combine }),
		revision: revisionFor,
		omitted,
		textBoxesMatched: 0,
		paragraphFormat(before, after) {
			if (!options.compareFormatting) return undefined;
			const prior = priorParagraphProperties(before, after, options.original, revised);
			if (prior === null) {
				omitted.add('paragraphFormatting');
				warn(
					'Some prior paragraph formatting refers to a style, list or relationship that cannot be restored safely.',
				);
			}
			return prior ? revisionFor('paragraphChange', prior) : undefined;
		},
		blockId: () => `compare-block-${++blocks}`,
		deletedParagraphs: new Map(),
		pairedMarks: new Map(),
		importComments,
		sourceImage,
		importRun(source) {
			let image = source.image;
			if (image) {
				const carried = sourceImage(image);
				if (!carried) {
					if (image.textBoxContent || image.textBoxText || image.shape?.groupChildren)
						omitted.add('textBoxes');
					warn('Pictures and drawings deleted from the original are not shown in the comparison.');
					return undefined;
				}
				image = carried;
			}
			if (source.noteReference && !options.canImportNote(source.noteReference)) {
				omitted.add('notes');
				warn('Footnote and endnote references deleted from the original are not shown.');
				return undefined;
			}
			const run: TextRun = { ...source, ...(image && { image }) };
			delete run.revision;
			delete run.formatRevision;
			if (source.commentIds) {
				const ids = importComments(source.commentIds);
				if (ids.length) run.commentIds = ids;
				else delete run.commentIds;
			}
			delete run.contentControl;
			delete run.outerContentControls;
			delete run.restoredRunPropertiesXml;
			if (run.style && !characterStyles[run.style]) delete run.style;
			return run;
		},
		importParagraph(source) {
			const paragraph: Paragraph = { ...source, runs: [] };
			for (const key of [
				'markRevision',
				'markInsertion',
				'formatRevision',
				'numberingRevision',
				'contentControl',
				'bookmarks',
				'bookmarkAnchors',
				'permissions',
				'sourceParagraphPropertiesXml',
				'restoredParagraphPropertiesXml',
				'dropCap',
			] as const)
				delete paragraph[key];
			if (paragraph.style && !paragraphStyles[paragraph.style]) delete paragraph.style;
			if (paragraph.numbering && !nums[String(paragraph.numbering.numId)])
				delete paragraph.numbering;
			return paragraph;
		},
		importCell(source) {
			const cell: TableCell = { ...source, paragraphs: [] };
			delete cell.nestedTables;
			delete cell.sourceBlocks;
			delete cell.contentControl;
			return cell;
		},
		sourceLayout: (tableId) => options.sourceLayouts.get(tableId),
		tableStyle(style) {
			if (!style) return undefined;
			if (tableStyles[style]) return style;
			const originals = options.original.tableStyles?.styles ?? {};
			if (!originals[style]) return undefined;
			for (let id: string | undefined = style; id && !tableStyles[id];) {
				const definition: TableStyleDefinition | undefined = originals[id];
				if (!definition || importedTableStyles.has(id)) break;
				importedTableStyles.set(id, definition);
				id = definition.basedOn;
			}
			return style;
		},
		importedTableStyles,
		summary,
		warn,
	};
}
