const enc = new TextEncoder();

function u16(n: number): number[] {
	return [n & 255, (n >> 8) & 255];
}

function u32(n: number): number[] {
	return [n & 255, (n >>> 8) & 255, (n >>> 16) & 255, (n >>> 24) & 255];
}

function central(name: string, localOffset: number, size: number): number[] {
	const file = enc.encode(name);
	return [
		...u32(0x02014b50),
		...u16(20),
		...u16(20),
		...[0, 0, 0, 0, 0, 0, 0, 0],
		...u32(0),
		...u32(size),
		...u32(size),
		...u16(file.length),
		...[0, 0, 0, 0, 0, 0, 0, 0],
		...u32(0),
		...u32(localOffset),
		...file,
	];
}

function local(name: string, data: string): number[] {
	const file = enc.encode(name);
	const body = enc.encode(data);
	return [
		...u32(0x04034b50),
		...u16(20),
		...[0, 0, 0, 0, 0, 0, 0, 0],
		...u32(0),
		...u32(body.length),
		...u32(body.length),
		...u16(file.length),
		...u16(0),
		...file,
		...body,
	];
}

/**
 * A zip whose end record gives a central-directory size of 2^32 - 64 and offset 0. Read unsigned
 * that is a directory of one decoy record at the start; JSZip reads the size as -64, finds the
 * directory shifted by 64 bytes of padding, and sees `[Content_Types].xml` twice. `repeats` is
 * how many records the real directory holds.
 */
export function signedSizeZip(repeats = 2): Uint8Array {
	const pad = 64;
	const decoy = central('benign.xml', 0, 0);
	const name = '[Content_Types].xml';
	const locals = Array.from({ length: repeats }, (_, i) => local(name, String(i).repeat(4)));
	const directoryLength = central(name, 0, 4).length * repeats;
	const zero = decoy.length + pad;
	let at = zero + directoryLength;
	const directory: number[] = [];
	for (const entry of locals) {
		directory.push(...central(name, at - zero, 4));
		at += entry.length;
	}
	const end = [
		...u32(0x06054b50),
		...u16(0),
		...u16(0),
		...u16(repeats),
		...u16(repeats),
		...u32(2 ** 32 - pad),
		...u32(0),
		...u16(0),
	];
	return new Uint8Array([
		...decoy,
		...end,
		...new Array<number>(pad - end.length).fill(0),
		...directory,
		...locals.flat(),
	]);
}
