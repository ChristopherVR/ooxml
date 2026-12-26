/** The picture that a paste event or a drop brings, as a file. */
export function imageFile(clipboard: DataTransfer | null): File | null {
	if (!clipboard) {
		return null;
	}
	const file = Array.from(clipboard.files).find((entry) => entry.type.startsWith('image/'));
	if (file) {
		return file;
	}
	for (const item of Array.from(clipboard.items)) {
		if (item.kind === 'file' && item.type.startsWith('image/')) {
			const image = item.getAsFile();
			if (image) {
				return image;
			}
		}
	}
	return null;
}
