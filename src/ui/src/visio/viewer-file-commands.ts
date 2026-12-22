import {
	FILE_COMMAND_EVENT,
	documentSaveMeta,
	documentSaveReason,
	fileCommandDetail,
	saveToStorageResult,
	type DocumentSaveMeta,
	type DocumentStorage,
	type VisioFileCommand,
} from 'ooxml-core/embedding';

/**
 * Announces a File command as the cancelable `file-command` event, the same contract as Word and
 * Excel. Returns false when a host canceled it to handle the command itself.
 */
export function announceFileCommand(host: HTMLElement, command: VisioFileCommand): boolean {
	return host.dispatchEvent(
		new CustomEvent(FILE_COMMAND_EVENT, {
			detail: fileCommandDetail(command),
			bubbles: true,
			composed: true,
			cancelable: true,
		}),
	);
}

/**
 * The extension a drawing is saved with: .vsdm for a macro-enabled drawing or template (its VBA
 * project is kept, never run), .vsdx for everything else (a template saves as a drawing).
 */
export function drawingExtension(fileName: string): 'vsdx' | 'vsdm' {
	return /\.vs[dt]m$/i.test(fileName.trim()) ? 'vsdm' : 'vsdx';
}

/**
 * The extension saved drawing bytes need: the one of the main content type the save wrote (.vsdx,
 * .vsdm, .vstx or .vstm), never the name the drawing was opened under, since Visio refuses a file
 * whose extension does not match its content type. The check (`ooxml-core/opc/vba`) loads on the
 * first save; if it cannot read the bytes, the extension follows the name (`drawingExtension`).
 */
export async function savedDrawingExtension(fileName: string, bytes: Uint8Array): Promise<string> {
	try {
		const { officePackageExtension } = await import('ooxml-core/opc/vba');
		const extension = await officePackageExtension(bytes);
		if (extension && /^vs[dt][xm]$/.test(extension)) return extension;
	} catch {
		// Not a package this check reads: name it as before.
	}
	return drawingExtension(fileName);
}

/** The name a drawing is saved under in host storage: its own name with the saved extension. */
export function storageFileName(
	fileName: string,
	extension: string = drawingExtension(fileName),
): string {
	const base = fileName.trim().replace(/\.vs[dt][xm]?$/i, '') || 'Drawing1';
	return `${base}.${extension}`;
}

/** Saves the drawing's bytes to the host's storage; resolves with the name it now has. */
export async function saveDrawingToStorage(
	storage: DocumentStorage,
	bytes: Uint8Array,
	fileName: string,
	onProgress?: DocumentSaveMeta['onProgress'],
): Promise<string> {
	return (await saveDrawingResult(storage, bytes, fileName, onProgress)).fileName;
}

/** A provider can deliver a separate file without switching the editor to that copy. */
export async function saveDrawingResult(
	storage: DocumentStorage,
	bytes: Uint8Array,
	fileName: string,
	onProgress?: DocumentSaveMeta['onProgress'],
	keepOriginal = false,
	/** The drawing has no file yet: its first save is a Save As under its own name. */
	startedNew = false,
) {
	const extension = await savedDrawingExtension(fileName, bytes);
	const name = storageFileName(fileName, extension);
	const target = keepOriginal ? name.replace(/\.[^.]+$/, `-copy.${extension}`) : name;
	const meta = documentSaveMeta(
		target,
		keepOriginal || startedNew ? 'saveAs' : documentSaveReason(fileName, target),
	);
	return saveToStorageResult(storage, bytes, {
		...meta,
		...(keepOriginal && { keepOriginal: true }),
		...(onProgress && { onProgress }),
	});
}

/** File > Open through the host's storage: the chosen drawing as a named File, or undefined. */
export async function openFromStorage(
	storage: DocumentStorage,
	doc: Document,
): Promise<File | undefined> {
	const file = await storage.open?.();
	if (!file) return undefined;
	const FileType = doc.defaultView?.File ?? File;
	return new FileType([new Uint8Array(file.bytes)], file.fileName);
}
