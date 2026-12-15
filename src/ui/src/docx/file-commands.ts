/**
 * File commands raised by the editor chrome (title bar, ribbon tab row and File backstage). Each
 * command is first announced as a cancelable `file-command` event so hosts can take over file
 * I/O; when no host cancels it, the editor performs a browser-only default (file picker, download,
 * print). `share` (the tab row's Share button) opens the shared Share dialog, which sets the
 * element's `collaboration`; a host with its own sharing cancels the event instead.
 */
import {
	fileCommandDetail,
	documentMimeType,
	type FileCommandDetail as SharedFileCommandDetail,
	type WordFileCommand,
} from 'ooxml-core/embedding';
import { emit } from './events';
import { protectedExtension } from './protected-copies';

/** The File commands this editor announces (the shared `ooxml-core/embedding` type). */
export type FileCommand = WordFileCommand;

/** The detail of `file-command`; the shared `ooxml-core/embedding` shape. */
export type FileCommandDetail =
	| SharedFileCommandDetail<FileCommand>
	| { command: 'openMergedDocument'; fileName: string; bytes: Uint8Array }
	| { command: 'openComparedDocument'; fileName: string; bytes: Uint8Array };

/** A host can open the generated DOCX in a separate session by canceling the file event. */
export function openMergedDocument(host: HTMLElement, bytes: Uint8Array, fileName: string): void {
	openGeneratedDocument(host, bytes, fileName, 'openMergedDocument');
}
export function openGeneratedDocument(
	host: HTMLElement,
	bytes: Uint8Array,
	fileName: string,
	command: 'openMergedDocument' | 'openComparedDocument',
): void {
	if (emit(host, 'file-command', { command, fileName, bytes }, { cancelable: true }))
		downloadBytes(bytes, fileName);
}

export function announceFileCommand(
	host: HTMLElement,
	command: FileCommand,
	fileName?: string,
): boolean {
	return emit(host, 'file-command', fileCommandDetail(command, fileName), { cancelable: true });
}

/** Wraps saved bytes in a Blob typed from the package's saved extension. */
export function wordBlob(bytes: Uint8Array, fileName: string): Blob {
	const type = /\.pdf$/i.test(fileName)
		? 'application/pdf'
		: /\.thmx$/i.test(fileName)
			? 'application/vnd.ms-officetheme'
			: documentMimeType(/\.do[ct][xm]?$/i.test(fileName) ? fileName : 'Document.docx');
	return new Blob([new Uint8Array(bytes)], { type });
}

/** Starts a browser download of `bytes` named `fileName`. */
export function downloadBytes(bytes: Uint8Array, fileName: string): void {
	const url = URL.createObjectURL(wordBlob(bytes, fileName));
	const anchor = document.createElement('a');
	anchor.href = url;
	anchor.download = fileName;
	anchor.style.display = 'none';
	document.body.append(anchor);
	anchor.click();
	anchor.remove();
	setTimeout(() => URL.revokeObjectURL(url), 1000);
}

/** Starts a browser download of `text` as a UTF-8 plain-text file. */
export function downloadText(text: string, fileName: string): void {
	const url = URL.createObjectURL(new Blob([text], { type: 'text/plain;charset=utf-8' }));
	const anchor = document.createElement('a');
	anchor.href = url;
	anchor.download = fileName;
	anchor.style.display = 'none';
	document.body.append(anchor);
	anchor.click();
	anchor.remove();
	setTimeout(() => URL.revokeObjectURL(url), 1000);
}

/** Whether `bytes` are a PDF (`%PDF-` within the first kilobyte), which the editor converts. */
export function isPdfBytes(bytes: Uint8Array): boolean {
	const head = String.fromCharCode(...bytes.subarray(0, 1024));
	return head.includes('%PDF-');
}

/** Replaces the extension of `fileName` (or appends one). */
export function withExtension(fileName: string, extension: string): string {
	const base = fileName.replace(/\.[^./\\]+$/, '') || 'Document';
	return `${base}.${extension}`;
}

/** A template choice changes the package kind only. The VBA state chooses x or m. */
export function wordOutputExtension(template: boolean, macros: boolean) {
	return template ? (macros ? 'dotm' : 'dotx') : macros ? 'docm' : 'docx';
}

/**
 * The name a document is saved under. The editor converts imported formats to WordprocessingML.
 */
export function docxFileName(fileName: string): string {
	return /\.(doc|rtf|odt|ott|fodt|pdf)$/i.test(fileName)
		? withExtension(fileName, 'docx')
		: fileName;
}

export function wordCopyName(target: string, source: string): string {
	return target.toLowerCase() === source.toLowerCase()
		? target.replace(/(\.[^./\\]+)$/, '-copy$1')
		: target;
}

/**
 * The name saved bytes go under: an imported format becomes .docx, and a package is named by the
 * main content type the save wrote (.docx, .docm, .dotx or .dotm), never by the name it was opened
 * under, since Word refuses a file whose extension does not match its content type. The check
 * (`ooxml-core/opc/vba`) loads on the first save; if it cannot read the bytes the name is kept.
 */
export async function savedWordFileName(fileName: string, bytes: Uint8Array): Promise<string> {
	const name = docxFileName(fileName);
	const protectedFormat = protectedExtension(bytes);
	if (protectedFormat) return withExtension(name, protectedFormat);
	try {
		const { officePackageExtension } = await import('ooxml-core/opc/vba');
		const extension = await officePackageExtension(bytes);
		if (extension && /^do[ct][xm]$/.test(extension)) return withExtension(name, extension);
	} catch {
		// Not a package this check reads: keep the name.
	}
	return name;
}
