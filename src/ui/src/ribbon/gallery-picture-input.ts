/** The raster types every browser shows and every Office version opens. */
const PICTURE_TYPES: readonly string[] = ['image/png', 'image/jpeg', 'image/gif', 'image/bmp'];

/** A chosen picture as a data URL, or `refused` for a file that cannot be used. */
export type PickedPicture = { data: string } | { refused: true };

function readPicture(file: File, maxBytes: number): Promise<PickedPicture> {
	if (!PICTURE_TYPES.includes(file.type) || file.size === 0 || file.size > maxBytes) {
		return Promise.resolve({ refused: true });
	}
	return new Promise((resolve) => {
		const reader = new FileReader();
		reader.onload = () =>
			resolve(typeof reader.result === 'string' ? { data: reader.result } : { refused: true });
		reader.onerror = () => resolve({ refused: true });
		reader.readAsDataURL(file);
	});
}

/**
 * Open the browser's file dialog for one picture of up to `maxBytes`. Resolves undefined when it
 * is cancelled. Call it from a click: browsers require one.
 */
export function pickPictureFile(
	document: Document,
	maxBytes = Number.POSITIVE_INFINITY,
): Promise<PickedPicture | undefined> {
	const input = document.createElement('input');
	input.type = 'file';
	input.accept = PICTURE_TYPES.join(',');
	return new Promise((resolve) => {
		input.addEventListener('cancel', () => resolve(undefined), { once: true });
		input.addEventListener(
			'change',
			() => {
				const file = input.files?.[0];
				resolve(file ? readPicture(file, maxBytes) : undefined);
			},
			{ once: true },
		);
		input.click();
	});
}
