// Excel 97-2003 (.xls and .xla, BIFF8) import through the shared ole2 reader. The reader is large and
// most workbooks are .xlsx, so it is loaded when the first .xls file is opened or saved.
import type { VbaProjectModel } from '../../vba/project';
import type { Workbook } from '../model';

export type LegacyXlsErrorCode = 'encrypted' | 'unsupported-version' | 'corrupt';

/** The .xls file cannot be opened: encrypted, older than Excel 97 (BIFF5 and before) or corrupt. */
export class LegacyXlsError extends Error {
	readonly code: LegacyXlsErrorCode;
	constructor(message: string, code: LegacyXlsErrorCode = 'corrupt') {
		super(message);
		this.name = 'LegacyXlsError';
		this.code = code;
	}
}

const toBytes = (input: Uint8Array | ArrayBuffer): Uint8Array =>
	input instanceof Uint8Array ? input : new Uint8Array(input);

export async function saveLegacyXls(
	workbook: Workbook,
	project?: VbaProjectModel,
): Promise<Uint8Array> {
	const { writeLegacyWorkbook } = await import('./legacy-xls-read');
	return writeLegacyWorkbook(workbook, project);
}

/** Loads an Excel 97-2003 workbook into the model (`workbook.format` is `'xls'`). */
export async function loadLegacyXls(input: Uint8Array | ArrayBuffer): Promise<Workbook> {
	const bytes = Uint8Array.from(toBytes(input));
	const { readLegacyWorkbook } = await import('./legacy-xls-read');
	return readLegacyWorkbook(bytes, true);
}
