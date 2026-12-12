/**
 * File commands raised by the title bar, the File backstage and shortcuts. Each is first announced
 * as a cancelable `file-command` event so hosts can take over file I/O; when no host cancels it the
 * editor runs a browser-only default (file picker, download, print).
 */
import { documentMimeType, fileCommandDetail } from 'ooxml-core/embedding';
import { xlsxSaveExtension, type SaveXlsxOptions, type Workbook } from 'ooxml-core/xlsx';
import { emit, type FileCommand } from './events';

export const XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
export const ODS_TYPE = 'application/vnd.oasis.opendocument.spreadsheet';
const TYPES: Record<string, string> = {
	xlsx: XLSX_TYPE,
	xlsm: documentMimeType('.xlsm'),
	xlam: documentMimeType('.xlam'),
	xltx: documentMimeType('.xltx'),
	xltm: documentMimeType('.xltm'),
	csv: 'text/csv;charset=utf-8',
	xls: 'application/vnd.ms-excel',
	ods: ODS_TYPE,
};

/** File types the Open picker accepts. */
export const OPEN_ACCEPT = '.xlsx,.xlsm,.xltx,.xltm,.xlam,.xlsb,.xls,.ods,.fods,.csv,.tsv,.txt';

/** Dispatches `file-command`; false when a host canceled it. */
export function announceFileCommand(
	host: HTMLElement,
	command: FileCommand,
	fileName?: string,
): boolean {
	return emit(host, 'file-command', fileCommandDetail(command, fileName));
}

export const extensionOf = (fileName: string): string =>
	/\.([^./\\]+)$/.exec(fileName)?.[1]?.toLowerCase() ?? '';

/** Replaces the extension of `fileName` (or appends one). */
export function withExtension(fileName: string, extension: string): string {
	const base = fileName.trim().replace(/\.[^./\\]+$/, '') || 'Book1';
	return `${base}.${extension}`;
}

/**
 * The extension a save writes. OpenDocument spreadsheets stay .ods (a flat .fods is saved as
 * .ods). An Excel package is named by its written package kind and whether it retains macros,
 * never by the name it was opened under. Excel refuses mismatched extensions and content types.
 */
export function saveExtension(
	fileName: string,
	workbook: Workbook | undefined,
	packageKind?: SaveXlsxOptions['packageKind'],
): ReturnType<typeof xlsxSaveExtension> | 'ods' {
	const extension = extensionOf(fileName);
	if ((extension === 'ods' || extension === 'fods') && !needsExcelPackage(workbook)) return 'ods';
	return workbook ? xlsxSaveExtension(workbook, packageKind ? { packageKind } : {}) : 'xlsx';
}

/** An OpenDocument name alone must never discard an add-in or macros. */
export function needsExcelPackage(workbook: Workbook | undefined): boolean {
	return workbook?.format === 'xlam' || !!workbook?.vba?.hasProject || !!workbook?.vba?.macroSheets;
}

export const workbookMime = (fileName: string): string => TYPES[extensionOf(fileName)] ?? XLSX_TYPE;

export function blobFor(bytes: Uint8Array, fileName: string): Blob {
	return new Blob([new Uint8Array(bytes)], { type: workbookMime(fileName) });
}

/** Starts a browser download of `bytes` named `fileName`. */
export function downloadBytes(
	doc: Document,
	bytes: Uint8Array,
	fileName: string,
	mime?: string,
): void {
	if (typeof URL.createObjectURL !== 'function') return;
	const url = URL.createObjectURL(
		mime ? new Blob([new Uint8Array(bytes)], { type: mime }) : blobFor(bytes, fileName),
	);
	const anchor = doc.createElement('a');
	anchor.href = url;
	anchor.download = fileName;
	anchor.style.display = 'none';
	doc.body.append(anchor);
	anchor.click();
	anchor.remove();
	setTimeout(() => URL.revokeObjectURL(url), 1000);
}

/** Opens the browser file picker; resolves with the chosen file's bytes and name. */
export function pickFile(
	root: ShadowRoot | HTMLElement,
	accept = OPEN_ACCEPT,
): Promise<{ bytes: Uint8Array; name: string } | undefined> {
	const doc = root.ownerDocument ?? document;
	const input = doc.createElement('input');
	input.type = 'file';
	input.accept = accept;
	input.hidden = true;
	root.append(input);
	return new Promise((resolve, reject) => {
		input.addEventListener('change', () => {
			const file = input.files?.[0];
			input.remove();
			if (!file) return resolve(undefined);
			file
				.arrayBuffer()
				.then((buffer) => resolve({ bytes: new Uint8Array(buffer), name: file.name }), reject);
		});
		input.addEventListener('cancel', () => {
			input.remove();
			resolve(undefined);
		});
		input.click();
	});
}
