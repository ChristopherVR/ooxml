import type {
	Block,
	Paragraph,
	ParagraphFormatting,
	RunFormatting,
	Table,
	TableCell,
	TextRun,
} from '../model';
import { twips } from '../units';
import type { ImportedDocument } from './import-document';
import { control, rtfBinaryData, type RtfGroup } from './rtf-syntax';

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
	field?: TextRun['field'];
	fieldInstanceId?: string;
	link?: TextRun['link'];
}

export class RtfStory {
	readonly blocks: Block[] = [];
	runs: TextRun[] = [];
	widths: number[] = [];
	fallback = 0;
	private cell: Paragraph[] = [];
	private row: TableCell[] = [];
	private table: Table | undefined;

	constructor(
		private readonly document: ImportedDocument,
		readonly noteKind?: 'footnote' | 'endnote',
	) {}

	paragraph(state: RtfState): void {
		const paragraph: Paragraph = {
			...state.para,
			type: 'paragraph',
			id: this.document.id(),
			runs: this.runs.length ? this.runs : [{ text: '' }],
			...(state.style && { style: state.style }),
			...(state.numId && { numbering: { numId: state.numId, level: state.level } }),
		};
		this.runs = [];
		if (state.inTable) this.cell.push(paragraph);
		else {
			this.table = undefined;
			this.blocks.push(paragraph);
		}
	}

	endCell(state: RtfState): void {
		if (this.runs.length || !this.cell.length) this.paragraph({ ...state, inTable: true });
		const edge = this.widths[this.row.length];
		const previous = this.widths[this.row.length - 1] ?? 0;
		this.row.push({
			paragraphs: this.cell,
			...(edge !== undefined && edge > previous && { widthTwips: twips(edge - previous) }),
		});
		this.cell = [];
	}

	endRow(state: RtfState): void {
		if (this.runs.length || this.cell.length || !this.row.length) this.endCell(state);
		if (!this.table) {
			this.table = { type: 'table', id: this.document.id(), rows: [], structureEditable: true };
			this.blocks.push(this.table);
		}
		this.table.rows.push(this.row);
		this.row = [];
		this.widths = [];
	}

	finish(state: RtfState): void {
		if (this.row.length || this.cell.length || (state.inTable && this.runs.length))
			this.endRow(state);
		if (this.runs.length) this.paragraph(state);
		this.table = undefined;
	}
}

const PICTURE_TYPES = new Map([
	['pngblip', 'png'],
	['jpegblip', 'jpg'],
	['emfblip', 'emf'],
	['wmetafile', 'wmf'],
]);

export function rtfPicture(
	group: RtfGroup,
	imported: ImportedDocument,
	limit: number,
): TextRun | undefined {
	const type = group.items.find((item) => item.kind === 'control' && PICTURE_TYPES.has(item.word));
	if (type?.kind !== 'control') return;
	const data = rtfBinaryData(group, limit);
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
