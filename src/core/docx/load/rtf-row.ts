import type { Block, TableCell } from '../model';
import { twips } from '../units';
import type { ImportedDocument } from './import-document';
import type { RtfControl } from './rtf-syntax';

interface CellDefinition {
	right?: number;
	horizontal?: 'restart' | 'continue';
	vertical?: 'restart' | 'continue';
	align?: TableCell['verticalAlign'];
}

/** Word can put the cell definitions after the cell contents, particularly
 * inside nesttableprops. Attach properties only when the whole row is known. */
export class RtfRow {
	cell: Block[] = [];
	cells: Block[][] = [];
	private left = 0;
	private definitions: CellDefinition[] = [];
	private next: CellDefinition = {};

	get pending(): boolean {
		return !!(this.cells.length || this.cell.length);
	}

	property({ word, value }: RtfControl): void {
		switch (word) {
			case 'trowd':
				this.left = 0;
				this.definitions = [];
				this.next = {};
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
			if (i > start) cell.gridSpan = i - start + 1;
			if (definition?.vertical) cell.verticalMerge = definition.vertical;
			if (definition?.align) cell.verticalAlign = definition.align;
			row.push(cell);
		}
		return row;
	}
}
