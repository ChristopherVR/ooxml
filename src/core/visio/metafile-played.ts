// The records of Windows metafiles, and the enhanced metafile some of them carry.

export const viewOf = (bytes: Uint8Array) =>
	new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);

export const isEmf = (bytes: Uint8Array): boolean =>
	bytes.length >= 88 && viewOf(bytes).getUint32(0, true) === 1;

/**
 * The frame of an enhanced metafile in pixels: the picture with the margin around what is drawn,
 * which Windows stretches over the place it is shown at. Undefined when the header has none.
 */
export function emfFrameSize(bytes: Uint8Array): { width: number; height: number } | undefined {
	const view = viewOf(bytes);
	const extent = (at: number, device: number) =>
		((view.getInt32(at + 8, true) - view.getInt32(at, true)) * view.getInt32(72 + device, true)) /
		view.getInt32(80 + device, true) /
		100;
	const width = extent(24, 0);
	const height = extent(28, 4);
	return width > 0 && height > 0 && width < Infinity && height < Infinity
		? { width, height }
		: undefined;
}

/**
 * The size an enhanced metafile was made for, in inches. Its pixels depend on the screen it was
 * recorded on, so this is what Visio inserts it at.
 */
export function emfFrameInches(bytes: Uint8Array): { width: number; height: number } | undefined {
	const view = viewOf(bytes);
	const extent = (at: number) => (view.getInt32(at + 8, true) - view.getInt32(at, true)) / 2540;
	const width = extent(24);
	const height = extent(28);
	return width > 0 && height > 0 ? { width, height } : undefined;
}

/** Where the records of a Windows metafile start, or its end when it has no header. */
function wmfRecords(view: DataView): number {
	const isHeader = (at: number) =>
		at + 18 <= view.byteLength &&
		[1, 2].includes(view.getUint16(at, true)) &&
		view.getUint16(at + 2, true) === 9;
	let header = 0;
	// Some writers pad the placeable header to 24 bytes, which Windows accepts.
	if (view.getUint32(0, true) === 0x9ac6cdd7) header = !isHeader(22) && isHeader(24) ? 24 : 22;
	return header + 18 <= view.byteLength
		? header + view.getUint16(header + 2, true) * 2
		: view.byteLength;
}

/** The records of a Windows metafile, up to the first that cannot be followed. */
export function* walkWmf(view: DataView): Generator<{ at: number; size: number; type: number }> {
	for (let at = wmfRecords(view); at + 6 <= view.byteLength;) {
		const size = view.getUint32(at, true) * 2;
		if (size < 6 || size > view.byteLength - at) return;
		yield { at, size, type: view.getUint16(at + 4, true) };
		at += size;
	}
}

/**
 * The metafile Windows plays for `bytes`. A Windows metafile made from an enhanced one carries that
 * one in comments, and it is the one drawn unless that copy is damaged.
 */
export function playedMetafile(bytes: Uint8Array): Uint8Array {
	if (isEmf(bytes) || bytes.length < 18) return bytes;
	const view = viewOf(bytes);
	let emf: Uint8Array | undefined;
	let filled = 0;
	for (const { at, size, type } of walkWmf(view)) {
		// META_ESCAPE, MFCOMMENT, the WMFC mark, and the comment type of an enhanced metafile.
		if (
			type !== 0x0626 ||
			size < 44 ||
			view.getUint16(at + 6, true) !== 15 ||
			view.getUint32(at + 10, true) !== 0x43464d57 ||
			view.getUint32(at + 14, true) !== 1
		)
			continue;
		const length = view.getUint32(at + 32, true);
		const total = view.getUint32(at + 40, true);
		if (total > bytes.length || length > size - 44) return bytes;
		emf ??= new Uint8Array(total);
		if (emf.length !== total || length > total - filled) return bytes;
		emf.set(bytes.subarray(at + 44, at + 44 + length), filled);
		filled += length;
	}
	return emf && filled === emf.length && isEmf(emf) ? emf : bytes;
}
