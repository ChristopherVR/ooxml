import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { continueNewPictureParts, newPicturePart } from './new-picture-parts';

const bytes = (...values: number[]) => Uint8Array.from(values);

/** Gives `a.png`, `b.png` and so on, each once. */
function names() {
	let next = 0;
	return () => `ppt/media/${String.fromCharCode(97 + next++)}.png`;
}

describe('the media part of a new picture', () => {
	it('is the same one each time for the same content', async () => {
		const zip = new JSZip();
		const allocate = names();
		const first = newPicturePart(zip, bytes(1, 2, 3), 'png', allocate);
		expect(newPicturePart(zip, bytes(1, 2, 3), 'PNG', allocate)).toBe(first);
		expect(newPicturePart(zip, bytes(1, 2, 4), 'png', allocate)).not.toBe(first);
		expect(newPicturePart(zip, bytes(1, 2, 3), 'jpeg', allocate)).not.toBe(first);
		expect(await zip.file(first)!.async('uint8array')).toEqual(bytes(1, 2, 3));
	});

	it('belongs to one package', () => {
		const allocate = names();
		const path = newPicturePart(new JSZip(), bytes(1), 'png', allocate);
		expect(newPicturePart(new JSZip(), bytes(1), 'png', allocate)).not.toBe(path);
	});

	it.each([
		['was removed', (zip: JSZip, path: string) => void zip.remove(path)],
		['has other content', (zip: JSZip, path: string) => void zip.file(path, 'other')],
	])('is written again when the part %s', async (_name, change) => {
		const zip = new JSZip();
		const allocate = names();
		const first = newPicturePart(zip, bytes(1, 2, 3), 'png', allocate);
		change(zip, first);
		const again = newPicturePart(zip, bytes(1, 2, 3), 'png', allocate);
		expect(again).not.toBe(first);
		expect(await zip.file(again)!.async('uint8array')).toEqual(bytes(1, 2, 3));
	});

	it('is found again in the package that was saved and opened', () => {
		const allocate = names();
		const before = new JSZip();
		const kept = newPicturePart(before, bytes(1), 'png', allocate);
		const lost = newPicturePart(before, bytes(2), 'png', allocate);
		const after = new JSZip();
		after.file(kept, bytes(1));
		continueNewPictureParts(before, after);
		expect(newPicturePart(after, bytes(1), 'png', allocate)).toBe(kept);
		expect(newPicturePart(after, bytes(2), 'png', allocate)).not.toBe(lost);
	});
});
