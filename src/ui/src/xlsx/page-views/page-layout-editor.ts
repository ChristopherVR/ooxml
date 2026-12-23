// The in-cell text box of Page Layout view. It sits over the cell on its page, commits through the
// edit session (so undo, recalculation and collaboration behave as in Normal view) and moves the
// selection like Excel: Enter down, Tab right, Escape discards.
import {
	cellInputText,
	correctCellInput,
	formulaFromR1C1,
	isFormulaText,
	type PageViewRect,
	type Worksheet,
} from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
import { selectCell, interactively } from 'ooxml-core/xlsx/ui';
import { excelProofing, updateCellSpellcheck } from '../proofing-options';

export interface PageEditorOptions {
	ctx: EditorContext;
	doc: Document;
	scaled: HTMLElement;
	/** The cell's rectangle in the scaled canvas, or undefined when no page shows it. */
	rectOf(row: number, col: number): PageViewRect | undefined;
	scale(): number;
	done(): void;
}

export interface PageEditor {
	readonly editing: boolean;
	begin(row: number, col: number, text: string): void;
	/** Saves the text in the box, as leaving it does. */
	finish(): void;
	rectFor(at: { row: number; col: number }): PageViewRect | undefined;
}

export function createPageEditor(o: PageEditorOptions): PageEditor {
	let input: HTMLInputElement | undefined;
	let endCurrent: ((next: 'down' | 'right' | 'none', save: boolean) => void) | undefined;
	const close = () => {
		const node = input;
		input = undefined;
		node?.remove();
	};
	const commit = (
		sheet: Worksheet | undefined,
		row: number,
		col: number,
		text: string,
		next: 'down' | 'right' | 'none',
		r1c1: boolean,
	) => {
		const session = o.ctx.session();
		// The view can show another sheet by now.
		const sheetIndex = sheet ? (session?.workbook.sheets.indexOf(sheet) ?? -1) : -1;
		close();
		if (session && sheetIndex >= 0 && !o.ctx.readOnly()) {
			try {
				const previous = cellInputText(session.workbook, sheetIndex, row, col);
				const corrected = correctCellInput(text, previous, excelProofing(o.ctx), {
					date1904: session.workbook.date1904,
				});
				const input =
					r1c1 && isFormulaText(corrected) ? formulaFromR1C1(corrected, { row, col }) : corrected;
				interactively(session, () => session.setCellInput(sheetIndex, row, col, input));
			} catch (error) {
				o.ctx.toast(error instanceof Error ? error.message : String(error), 'error');
			}
		}
		if (next !== 'none' && sheetIndex === o.ctx.activeSheet()) {
			o.ctx.selection.set(
				selectCell(sheetIndex, sheet, {
					row: row + (next === 'down' ? 1 : 0),
					col: col + (next === 'right' ? 1 : 0),
				}),
			);
		}
		o.done();
	};
	return {
		get editing() {
			return input !== undefined;
		},
		rectFor: (at) => o.rectOf(at.row, at.col),
		begin(row, col, text) {
			if (o.ctx.readOnly() || !o.ctx.session()) return;
			const rect = o.rectOf(row, col);
			if (!rect) return;
			endCurrent?.('none', false);
			const node = o.doc.createElement('input');
			const workbook = o.ctx.workbook();
			const sheet = workbook?.sheets[o.ctx.activeSheet()];
			const r1c1 = workbook?.refMode === 'R1C1';
			node.className = 'xpl-edit';
			node.type = 'text';
			node.value = text;
			const spelling = () => updateCellSpellcheck(node, o.ctx, true);
			spelling();
			node.addEventListener('input', spelling);
			node.setAttribute('aria-label', o.ctx.t('Edit cell'));
			node.style.cssText = `left:${rect.x}px;top:${rect.y}px;min-width:${rect.width}px;width:${Math.max(rect.width, 80)}px;height:${rect.height}px;font-size:${14.67 * o.scale()}px`;
			let finished = false;
			const end = (next: 'down' | 'right' | 'none', save: boolean) => {
				if (finished) return;
				finished = true;
				endCurrent = undefined;
				if (save) commit(sheet, row, col, node.value, next, r1c1);
				else {
					close();
					o.done();
				}
			};
			node.addEventListener('keydown', (event) => {
				event.stopPropagation();
				if (event.key === 'Enter') {
					event.preventDefault();
					end('down', true);
				} else if (event.key === 'Tab') {
					event.preventDefault();
					end('right', true);
				} else if (event.key === 'Escape') {
					event.preventDefault();
					end('none', false);
				}
			});
			node.addEventListener('blur', () => end('none', true));
			input = node;
			endCurrent = end;
			o.scaled.append(node);
			node.focus();
			node.setSelectionRange(node.value.length, node.value.length);
		},
		finish() {
			endCurrent?.('none', true);
		},
	};
}
