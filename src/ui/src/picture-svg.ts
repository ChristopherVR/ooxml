/** An SVG picture beside its raster: Office keeps a PNG for the readers that draw no SVG. */

/** A square of it is still within the pixels the picture editor takes (16 million). */
const MAX_SIDE = 4000;

/**
 * `png` is drawn smaller for an SVG of a huge size, or with its longest side at `side` pixels;
 * `width` and `height` are the SVG's own.
 */
export async function rasterizeSvg(
	svg: Uint8Array,
	side?: number,
): Promise<{ png: Uint8Array; width: number; height: number }> {
	// As an image, never as markup of the page: scripts and links to other files do nothing there.
	const url = URL.createObjectURL(new Blob([svg.slice()], { type: 'image/svg+xml' }));
	try {
		const image = new Image();
		image.src = url;
		await image.decode().catch(() => {
			throw new Error('The SVG picture could not be read; the file may be damaged.');
		});
		const width = image.naturalWidth || 300;
		const height = image.naturalHeight || 150;
		const longest = Math.max(width, height);
		const scale = Math.min(side ? side / longest : 1, MAX_SIDE / longest);
		const canvas = document.createElement('canvas');
		canvas.width = Math.max(1, Math.round(width * scale));
		canvas.height = Math.max(1, Math.round(height * scale));
		canvas.getContext('2d')!.drawImage(image, 0, 0, canvas.width, canvas.height);
		const blob = await new Promise<Blob | null>((resolve) => canvas.toBlob(resolve, 'image/png'));
		if (!blob) throw new Error('The SVG picture could not be converted to PNG.');
		return { png: new Uint8Array(await blob.arrayBuffer()), width, height };
	} finally {
		URL.revokeObjectURL(url);
	}
}
