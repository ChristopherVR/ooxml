import { deflateRawSync } from 'node:zlib';

/** One entry of {@link oddZipOf}: stored raw as `name`, optionally named by a Unicode Path field. */
export interface OddEntry {
	name: string;
	text: string;
	/** The name a Unicode Path extra field (0x7075) gives the entry instead of `name`. */
	unicodePath?: string;
}

export interface OddZipOptions {
	/** Bytes put before the first local header (offsets stay relative to the zip start). */
	prepend?: number;
	/** Bytes put after the end-of-central-directory record. */
	trailing?: number;
	/** Saturate the end record and describe the directory in a zip64 record. */
	zip64?: boolean;
}

function crc32(data: Buffer): number {
	let crc = 0xffffffff;
	for (const byte of data) {
		crc ^= byte;
		for (let k = 0; k < 8; k++) crc = (crc >>> 1) ^ (0xedb88320 & -(crc & 1));
	}
	return (crc ^ 0xffffffff) >>> 0;
}

/** A zip with the unusual layouts a reader tolerates: prepended data, trailing data, zip64. */
export function oddZipOf(entries: readonly OddEntry[], options: OddZipOptions = {}): Uint8Array {
	const prepend = Buffer.alloc(options.prepend ?? 0, 0x20);
	const bodies: Buffer[] = [];
	const directory: Buffer[] = [];
	let offset = 0;
	for (const { name, text, unicodePath } of entries) {
		const data = deflateRawSync(Buffer.from(text));
		const file = Buffer.from(name, 'utf8');
		const local = Buffer.alloc(30);
		local.writeUInt32LE(0x04034b50, 0);
		local.writeUInt16LE(20, 4);
		local.writeUInt16LE(8, 8);
		local.writeUInt32LE(data.length, 18);
		local.writeUInt32LE(Buffer.byteLength(text), 22);
		local.writeUInt16LE(file.length, 26);
		let extra = Buffer.alloc(0);
		if (unicodePath !== undefined) {
			const path = Buffer.from(unicodePath, 'utf8');
			extra = Buffer.alloc(4 + 5 + path.length);
			extra.writeUInt16LE(0x7075, 0);
			extra.writeUInt16LE(5 + path.length, 2);
			extra.writeUInt8(1, 4);
			extra.writeUInt32LE(crc32(file), 5);
			path.copy(extra, 9);
		}
		const central = Buffer.alloc(46);
		central.writeUInt32LE(0x02014b50, 0);
		central.writeUInt16LE(20, 4);
		central.writeUInt16LE(20, 6);
		central.writeUInt16LE(8, 10);
		central.writeUInt32LE(data.length, 20);
		central.writeUInt32LE(Buffer.byteLength(text), 24);
		central.writeUInt16LE(file.length, 28);
		central.writeUInt16LE(extra.length, 30);
		central.writeUInt32LE(offset, 42);
		const body = Buffer.concat([local, file, data]);
		bodies.push(body);
		directory.push(central, file, extra);
		offset += body.length;
	}
	const dir = Buffer.concat(directory);
	const tail: Buffer[] = [];
	const end = Buffer.alloc(22);
	end.writeUInt32LE(0x06054b50, 0);
	if (options.zip64) {
		const record = Buffer.alloc(56);
		record.writeUInt32LE(0x06064b50, 0);
		record.writeUInt32LE(44, 4);
		record.writeUInt32LE(entries.length, 24);
		record.writeUInt32LE(entries.length, 32);
		record.writeUInt32LE(dir.length, 40);
		record.writeUInt32LE(offset, 48);
		const locator = Buffer.alloc(20);
		locator.writeUInt32LE(0x07064b50, 0);
		locator.writeUInt32LE(offset + dir.length, 8);
		locator.writeUInt32LE(1, 16);
		tail.push(record, locator);
		end.writeUInt16LE(0xffff, 8);
		end.writeUInt16LE(0xffff, 10);
		end.writeUInt32LE(0xffffffff, 12);
		end.writeUInt32LE(0xffffffff, 16);
	} else {
		end.writeUInt16LE(entries.length, 8);
		end.writeUInt16LE(entries.length, 10);
		end.writeUInt32LE(dir.length, 12);
		end.writeUInt32LE(offset, 16);
	}
	return new Uint8Array(
		Buffer.concat([
			prepend,
			...bodies,
			dir,
			...tail,
			end,
			Buffer.alloc(options.trailing ?? 0, 0x41),
		]),
	);
}
