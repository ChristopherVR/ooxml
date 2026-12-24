import { documentMimeType } from 'ooxml-core/embedding';

/** Starts a browser download of `blob` named `fileName`, from the page `doc` belongs to. */
export function startDownload(doc: Document, blob: Blob, fileName: string): void {
	const url = URL.createObjectURL(blob);
	const anchor = doc.createElement('a');
	anchor.href = url;
	anchor.download = fileName;
	anchor.style.display = 'none';
	doc.body.append(anchor);
	try {
		anchor.click();
	} finally {
		anchor.remove();
		setTimeout(() => URL.revokeObjectURL(url), 1000);
	}
}

/** Starts a browser download of an Office file (or a `.zip`), typed by its extension. */
export function downloadFile(doc: Document, bytes: Uint8Array, fileName: string): void {
	const type = /\.zip$/iu.test(fileName) ? 'application/zip' : documentMimeType(fileName);
	startDownload(doc, new Blob([new Uint8Array(bytes)], { type }), fileName);
}
