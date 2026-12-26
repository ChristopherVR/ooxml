/**
 * Whether two pictures show the same. The clipboard of a system writes a picture again, so the bytes
 * say nothing.
 *
 * @module render/same-picture
 */
/** A channel can change by this much on its way through the clipboard. */
const TOLERANCE = 24;

/** Width and height of a PNG, which is what a clipboard gives a page. */
async function pngSize(blob: Blob): Promise<string | undefined> {
	const bytes = new DataView(await blob.slice(0, 24).arrayBuffer());
	return bytes.byteLength === 24 && bytes.getUint32(0) === 0x89504e47
		? `${bytes.getUint32(16)} ${bytes.getUint32(20)}`
		: undefined;
}

async function pixels(blob: Blob): Promise<Uint8ClampedArray | undefined> {
	const bitmap = await createImageBitmap(blob);
	try {
		const canvas = document.createElement('canvas');
		canvas.width = bitmap.width;
		canvas.height = bitmap.height;
		const context = canvas.getContext('2d', { willReadFrequently: true });
		context?.drawImage(bitmap, 0, 0);
		return context?.getImageData(0, 0, bitmap.width, bitmap.height).data;
	} finally {
		bitmap.close();
	}
}

/**
 * Whether `other`, from outside, shows what `own` does. It is only decoded when it is as large as
 * `own`. A browser that cannot compare them says that pictures of one size are the same.
 */
export async function isSamePicture(own: Blob | null, other: Blob): Promise<boolean> {
	if (!own) return false;
	const [a, b] = await Promise.all([pngSize(own), pngSize(other)]);
	if (!a || a !== b) return false;
	try {
		const [left, right] = await Promise.all([pixels(own), pixels(other)]);
		if (!left || !right) return true;
		if (left.length !== right.length) return false;
		for (let at = 0; at < left.length; at += 4) {
			// What is transparent has no colour to compare.
			const [p, q] = [left[at + 3]!, right[at + 3]!];
			if (Math.abs(p - q) > TOLERANCE) return false;
			for (let channel = 0; channel < 3; channel++) {
				const difference = left[at + channel]! * p - right[at + channel]! * q;
				if (Math.abs(difference) > TOLERANCE * 255) return false;
			}
		}
		return true;
	} catch {
		return true;
	}
}
