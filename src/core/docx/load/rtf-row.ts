import type { Block, Table, TableCell } from '../model';
import type { TableBorders, TableRowProperties } from '../table-model';
import { twips } from '../units';
import type { ImportedDocument } from './import-document';
import { RtfBorders, givenBorders, rowProperty, shadeCell, type RtfShading } from './rtf-cell';
import { readPadding, statedMargins, type RtfPadding } from './rtf-margins';
import type { RtfControl } from './rtf-syntax';
import type { RtfRowShape } from './rtf-table-shape';

interface CellDefinition {
	right?: number;
	horizontal?: 'restart' | 'continue';
	vertical?: 'restart' | 'continue';
	align?: TableCell['verticalAlign'];
	borders?: TableBorders;
	shading?: RtfShading;
	padding?: RtfPadding;
}

const noPadding = (): RtfPadding => ({ sizes: {}, units: {} });

/** Word can put the cell definitions after the cell contents, particularly
 * inside nesttableprops. Attach properties only when the whole row is known. */
export class RtfRow {
	cell: Block[] = [];
	cells: Block[][] = [];
	private left = 0;
	private definitions: CellDefinition[] = [];
	private next: CellDefinition = {};
	private borders: TableBorders | undefined;
	private readonly lines: RtfBorders;
	private gap: number | undefined;
	private padding: RtfPadding | undefined;
	private rightToLeft = false;
	private ends: (number | undefined)[] = [];
	/** What the row says of itself, and of the table it belongs to. */
	properties: TableRowProperties = {};
	alignment: Table['alignment'];

	constructor(private readonly palette: readonly (string | undefined)[]) {
		this.lines = new RtfBorders(palette);
	}

	get tableBorders(): TableBorders | undefined {
		return givenBorders(this.borders);
	}

	/** Where the finished row and its cells stand, and their margins. */
	get shape(): RtfRowShape {
		const { left, ends, rightToLeft } = this;
		return { left, ends, rightToLeft, margins: statedMargins(this.padding, this.gap) };
	}

	get pending(): boolean {
		return !!(this.cells.length || this.cell.length);
	}

	property(item: RtfControl): void {
		const { word, value } = item;
		if (
			this.lines.read(item, (part) =>
				part === 'cell' ? (this.next.borders ??= {}) : (this.borders ??= {}),
			) ||
			rowProperty(this.properties, item) ||
			readPadding(item, (part) =>
				part === 'cell' ? (this.next.padding ??= noPadding()) : (this.padding ??= noPadding()),
			)
		)
			return;
		switch (word) {
			case 'trowd':
				this.left = 0;
				this.definitions = [];
				this.next = {};
				this.borders = undefined;
				this.properties = {};
				this.alignment = undefined;
				this.gap = undefined;
				this.padding = undefined;
				this.rightToLeft = false;
				break;
			case 'trgaph':
				this.gap = value;
				break;
			case 'taprtl':
				this.rightToLeft = value !== 0;
				break;
			case 'trql':
				this.alignment = 'left';
				break;
			case 'trqc':
				this.alignment = 'center';
				break;
			case 'trqr':
				this.alignment = 'right';
				break;
			case 'clcbpat':
				this.next.shading = { ...this.next.shading, back: value ?? 0 };
				break;
			case 'clcfpat':
				this.next.shading = { ...this.next.shading, fore: value ?? 0 };
				break;
			case 'clshdng':
				this.next.shading = { ...this.next.shading, amount: value ?? 0 };
				break;
			case 'trleft':
				if (value !== undefined && Math.abs(value) <= 31680) this.left = value;
				break;
			case 'clmgf':
				this.next.horizontal = 'restart';
				break;
			case 'clmrg':
				this.next.horizontal = 'continue';
				break;
			case 'clvmgf':
				this.next.vertical = 'restart';
				break;
			case 'clvmrg':
				this.next.vertical = 'continue';
				break;
			case 'clvertalt':
				this.next.align = 'top';
				break;
			case 'clvertalc':
				this.next.align = 'center';
				break;
			case 'clvertalb':
				this.next.align = 'bottom';
				break;
			case 'cellx':
				if (value !== undefined && Math.abs(value) <= 31680) this.next.right = value;
				this.definitions.push(this.next);
				this.next = {};
		}
	}

	endCell(): void {
		this.cells.push(this.cell);
		this.cell = [];
	}

	finish(document: ImportedDocument): TableCell[] {
		if (this.cell.length || !this.cells.length) this.endCell();
		const row: TableCell[] = [];
		this.ends = [];
		for (let i = 0; i < this.cells.length; i++) {
			const start = i;
			const blocks = this.cells[i]!;
			const definition = this.definitions[i];
			if (definition?.horizontal === 'restart') {
				while (i + 1 < this.cells.length && this.definitions[i + 1]?.horizontal === 'continue') {
					const continuation = this.cells[++i]!;
					for (const block of continuation) blocks.push(block);
				}
			}
			const cell = document.tableCell(blocks);
			const left = start ? this.definitions[start - 1]?.right : this.left;
			const right = this.definitions[i]?.right;
			if (right !== undefined && left !== undefined && right > left)
				cell.widthTwips = twips(right - left);
			this.ends.push(right);
			if (i > start) cell.gridSpan = i - start + 1;
			if (definition?.vertical) cell.verticalMerge = definition.vertical;
			if (definition?.align) cell.verticalAlign = definition.align;
			const borders = givenBorders(definition?.borders);
			if (borders) cell.borders = borders;
			const margins = statedMargins(definition?.padding);
			if (Object.keys(margins).length) cell.margins = margins;
			if (definition?.shading) shadeCell(cell, definition.shading, this.palette);
			row.push(cell);
		}
		return row;
	}
}
