import type { CellValue } from '../../xlsx/model';
import type { ExcelBookInput } from './excel-book';
import { VbaHostError } from './host-objects';
import type { VbaWorksheetPort } from './office-excel';

/** Every member of a sheet port that changes the workbook, its selection or its sheet on screen. */
type SheetChange =
	| 'rename'
	| 'setVisible'
	| 'activate'
	| 'select'
	| 'batch'
	| 'applyStyle'
	| 'setRichText'
	| 'clearFormats'
	| 'setNumberFormat'
	| 'merge'
	| 'write'
	| 'writeFormulas'
	| 'clearContents'
	| 'edit';

/** The sheets of a linked workbook: what a macro reads, and nothing it could change. */
export type VbaLinkedSheetPort = Omit<VbaWorksheetPort, SheetChange>;

/**
 * The workbook whose project runs when it is not the workbook on screen: a button there named one
 * of its macros. `ThisWorkbook` and the document modules are this workbook; `ActiveWorkbook`,
 * `ActiveSheet`, `Selection` and unqualified ranges stay the workbook on screen.
 */
export interface ExcelLinkedBook extends Omit<
	ExcelBookInput,
	'sheets' | 'readOnly' | 'extras' | 'edits'
> {
	readonly sheets: () => readonly VbaLinkedSheetPort[];
	/** Evaluates a formula over this workbook's own cells, as `evaluate` does for the other one. */
	readonly evaluate?: (formula: string) => CellValue[][];
}

const refuse = () => {
	throw new VbaHostError(1004, 'The linked workbook is read-only.');
};
const refused: Readonly<Record<SheetChange, PropertyDescriptor>> = {
	rename: { value: refuse },
	setVisible: { value: refuse },
	activate: { value: refuse },
	select: { value: refuse },
	batch: { value: refuse },
	applyStyle: { value: refuse },
	setRichText: { value: refuse },
	clearFormats: { value: refuse },
	setNumberFormat: { value: refuse },
	merge: { value: refuse },
	write: { value: refuse },
	writeFormulas: { value: refuse },
	clearContents: { value: refuse },
	edit: { value: refuse },
};

/**
 * The linked workbook as the host reads it, and which sheets are its own. A port the caller gave
 * a writing member by mistake still refuses to write.
 */
export function linkedBook(linked: ExcelLinkedBook) {
	const ports = new WeakMap<object, VbaWorksheetPort>();
	const own = new WeakSet<object>();
	const guarded = (sheet: VbaLinkedSheetPort): VbaWorksheetPort => {
		let port = ports.get(sheet);
		if (!port) {
			const identity = sheet.identity ?? sheet;
			// The members are read through the original, whose getters answer for the live workbook.
			port = Object.create(sheet, {
				...refused,
				identity: { value: identity },
			}) as VbaWorksheetPort;
			ports.set(sheet, port);
			own.add(identity);
		}
		return port;
	};
	const input: ExcelBookInput = {
		...linked,
		sheets: () => linked.sheets().map(guarded),
		readOnly: () => true,
	};
	return { input, owns: (sheet: VbaWorksheetPort) => own.has(sheet.identity ?? sheet) };
}
