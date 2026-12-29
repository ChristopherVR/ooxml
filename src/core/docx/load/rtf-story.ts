import type {
	Block,
	Paragraph,
	ParagraphFormatting,
	RunFormatting,
	Table,
	TextRun,
} from '../model';
import type { ImportedDocument } from './import-document';
import type { RtfBookmarks } from './rtf-bookmarks';
import type { RtfFormatChange, RtfFormatChanges } from './rtf-format-changes';
import type { RtfRevisionState } from './rtf-revisions';
import { RtfRow } from './rtf-row';
import { isReadableBmp } from './rtf-bitmap-check';
import { rtfPictureData } from './rtf-picture-data';
import { control, type RtfControl, type RtfGroup } from './rtf-syntax';
import { shapeRtfTable, type RtfRowShape } from './rtf-table-shape';

/** Scoped formatting and parser flags. Output buffers are shared across groups in one story. */
export interface RtfState {
	run: RunFormatting;
	para: ParagraphFormatting;
	style?: string;
	characterStyle?: string;
	numId?: number;
	level: number;
	uc: number;
	inTable: boolean;
	tableDepth?: number;
	field?: TextRun['field'];
	fieldInstanceId?: string;
	link?: TextRun['link'];
	revision?: RtfRevisionState;
	/** Tracked changes of the formatting of the text and of the paragraph. */
	runChange?: RtfFormatChange;
	paraChange?: RtfFormatChange;
}

export class RtfStory {
	readonly blocks: Block[] = [];
	runs: TextRun[] = [];
	fallback = 0;
	private readonly levels: RtfRow[] = [];
	private sectionStart = 0;
	/** The rows of each table that can still get more. */
	private readonly shapes = new Map<Table, RtfRowShape[]>();

	constructor(
		private readonly document: ImportedDocument,
		readonly noteKind?: 'footnote' | 'endnote' | 'comment',
		readonly bookmarks?: RtfBookmarks,
		private readonly formatChanges?: RtfFormatChanges,
	) {}

	private row(depth: number): RtfRow {
		if (!Number.isInteger(depth) || depth < 1 || depth > 32)
			throw new Error('RTF table nesting exceeds the supported depth.');
		while (this.levels.length < depth) this.levels.push(new RtfRow(this.document.palette));
		return this.levels[depth - 1]!;
	}

	get nestedDepth(): number {
		return Math.max(2, this.levels.length);
	}

	property(item: RtfControl, depth = 1): void {
		// A paragraph's borders use the same controls: without a table there is no row to describe.
		if (/^(?:br|box|ch)/.test(item.word) && this.levels.length < depth) return;
		this.row(depth).property(item);
	}

	paragraph(state: RtfState, depth = state.inTable ? state.tableDepth || 1 : 0): void {
		this.document.onParagraph?.();
		const paragraph: Paragraph = {
			...state.para,
			type: 'paragraph',
			id: this.document.id(),
			runs: this.runs.length ? this.runs : [{ text: '' }],
			...(state.style && { style: state.style }),
			...(state.numId && { numbering: { numId: state.numId, level: state.level } }),
		};
		if (state.revision) {
			const change = this.document.revisions?.of(state.revision);
			if (change) paragraph.markRevision = change;
		}
		const formatted = this.formatChanges?.paragraph(state);
		if (formatted) paragraph.formatRevision = formatted;
		this.bookmarks?.paragraph(paragraph);
		this.runs = [];
		this.closeTo(depth);
		if (depth) this.row(depth).cell.push(paragraph);
		else this.blocks.push(paragraph);
	}

	endCell(state: RtfState, depth = 1): void {
		this.closeTo(depth);
		const level = this.row(depth);
		if (this.runs.length || !level.cell.length) this.paragraph(state, depth);
		level.endCell();
	}

	private closeTo(depth: number): void {
		while (this.levels.length > depth) {
			const level = this.levels.pop()!;
			if (!level.pending) continue;
			const parent = this.levels.at(-1);
			const blocks = parent?.cell ?? this.blocks;
			const last = blocks.at(-1);
			const row = level.finish(this.document);
			if (last?.type === 'table' && (parent || blocks.length > this.sectionStart)) {
				last.rows.push(row);
				last.rowProperties!.push(level.properties);
				this.shapes.get(last)?.push(level.shape);
			} else {
				const { tableBorders: borders, alignment } = level;
				const table: Table = {
					type: 'table',
					id: this.document.id(),
					rows: [row],
					rowProperties: [level.properties],
					structureEditable: true,
					...(borders && { borders }),
					...(alignment && { alignment }),
				};
				blocks.push(table);
				this.shapes.set(table, [level.shape]);
			}
		}
	}

	endRow(state: RtfState, depth = 1): void {
		this.closeTo(depth);
		const level = this.row(depth);
		if (this.runs.length || level.cell.length || !level.cells.length) this.endCell(state, depth);
		this.closeTo(depth - 1);
	}

	finish(state: RtfState): void {
		if (this.runs.length) this.paragraph(state);
		this.closeTo(0);
		// No row is added to a table before a section break.
		for (const [table, rows] of this.shapes) shapeRtfTable(table, rows);
		this.shapes.clear();
		this.sectionStart = this.blocks.length;
	}
}

const PICTURE_TYPES = new Map([
	['pngblip', 'png'],
	['jpegblip', 'jpg'],
	['emfblip', 'emf'],
	['wmetafile', 'wmf'],
	['dibitmap', 'bmp'],
]);

export function rtfPicture(
	group: RtfGroup,
	imported: ImportedDocument,
	limit: number,
): TextRun | undefined {
	const type = group.items.find((item) => item.kind === 'control' && PICTURE_TYPES.has(item.word));
	if (type?.kind !== 'control') return;
	const data = rtfPictureData(group, limit, isReadableBmp);
	if (!data) return;
	const size = (key: string) => {
		const goal = control(group, `pic${key}goal`);
		return Math.min(
			2112,
			Math.max(1, goal === undefined ? (control(group, `pic${key}`) ?? 96) : goal / 15),
		);
	};
	return imported.picture(data, PICTURE_TYPES.get(type.word)!, size('w'), size('h'));
}
