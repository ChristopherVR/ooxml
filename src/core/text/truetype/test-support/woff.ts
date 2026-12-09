import { zlibSync } from 'fflate';
import { pad4 } from '../sfnt-write';

/** `sfnt` packed as WOFF 1.0: each table zlib-compressed when that is smaller, else stored. */
export function toWoff(sfnt: Uint8Array): Uint8Array {
	const view = new DataView(sfnt.buffer, sfnt.byteOffset, sfnt.byteLength);
	const numTables = view.getUint16(4);
	const tables = Array.from({ length: numTables }, (_, i) => {
		const at = 12 + i * 16;
		const offset = view.getUint32(at + 8);
		const length = view.getUint32(at + 12);
		const orig = sfnt.subarray(offset, offset + length);
		const packed = zlibSync(orig);
		return {
			tag: view.getUint32(at),
			checksum: view.getUint32(at + 4),
			orig,
			stored: packed.length < orig.length ? packed : orig,
		};
	});
	let total = 44 + numTables * 20;
	for (const t of tables) total += pad4(t.stored.length);
	const out = new Uint8Array(total);
	const w = new DataView(out.buffer);
	w.setUint32(0, 0x774f4646);
	w.setUint32(4, view.getUint32(0));
	w.setUint32(8, total);
	w.setUint16(12, numTables);
	w.setUint32(16, sfnt.length);
	let offset = 44 + numTables * 20;
	tables.forEach((t, i) => {
		const at = 44 + i * 20;
		w.setUint32(at, t.tag);
		w.setUint32(at + 4, offset);
		w.setUint32(at + 8, t.stored.length);
		w.setUint32(at + 12, t.orig.length);
		w.setUint32(at + 16, t.checksum);
		out.set(t.stored, offset);
		offset += pad4(t.stored.length);
	});
	return out;
}
