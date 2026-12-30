/**
 * WebKit on Windows can intermittently report NotFoundError for a readable file
 * whose modification time is an exact second, as happens after extracting a ZIP.
 * Retry only that read on the same Blob. Never reopen a path or repeat an import.
 */
export async function readLocalBytes(file) {
	const deadline = performance.now() + 250;
	for (let attempt = 1; ; attempt++) {
		try {
			return new Uint8Array(await file.arrayBuffer());
		} catch (error) {
			if (error?.name !== 'NotFoundError' || attempt >= 10 || performance.now() >= deadline)
				throw error;
		}
	}
}
