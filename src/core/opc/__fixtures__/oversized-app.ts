import { Readable } from 'node:stream';
import { createDeflateRaw, deflateRawSync } from 'node:zlib';

import { strToU8, unzipSync, zipSync, type Zippable } from 'fflate';
import { lyingZipOf, type LyingEntry } from './lying-zip';
import { PROPERTY_PART_NAMES } from '../properties/types';

/**
 * An extended-properties part whose `Template` is `bytes` long: the shape of a 92 KB package
 * holding a 48 MB `docProps/app.xml` (issue 701). `Company` stays short, so a reader that
 * parses the part shows it.
 */
export function oversizedAppXml(bytes: number): string {
	const unit = 'Normal_x005F';
	return (
		'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
		'<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">' +
		`<Template>${unit.repeat(Math.ceil(bytes / unit.length))}</Template>` +
		'<Company>Contoso</Company></Properties>'
	);
}

/** `pkg` with its `docProps/app.xml` replaced by `xml`, the other entries kept. */
export function withAppProperties(pkg: Uint8Array, xml: string): Uint8Array {
	const entries: Zippable = unzipSync(pkg);
	entries[PROPERTY_PART_NAMES.app] = [strToU8(xml), { level: 1 }];
	return zipSync(entries);
}

/**
 * `pkg` with an extended-properties part of about `bytes` bytes, deflated as a stream so the
 * part is never held whole: a cheap input for resource limits. CRC fields are zero, as in
 * {@link lyingZipOf}; readers do not check them on open.
 */
export async function withStreamedAppProperties(pkg: Uint8Array, bytes: number): Promise<Uint8Array> {
	const head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
		'<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Template>';
	const tail = '</Template><Company>Contoso</Company></Properties>';
	const chunk = Buffer.from('Normal_x005F'.repeat(1 << 16));
	const count = Math.ceil(bytes / chunk.length);
	const source = Readable.from(
		(function* () {
			yield Buffer.from(head);
			for (let i = 0; i < count; i++) yield chunk;
			yield Buffer.from(tail);
		})(),
	);
	const out: Buffer[] = [];
	for await (const piece of source.pipe(createDeflateRaw({ level: 1 }))) out.push(piece as Buffer);
	const entries: LyingEntry[] = Object.entries(unzipSync(pkg))
		.filter(([name]) => name !== PROPERTY_PART_NAMES.app)
		.map(([name, data]) => ({ name, data: deflateRawSync(data), declared: data.byteLength }));
	const declared = head.length + count * chunk.length + tail.length;
	entries.push({ name: PROPERTY_PART_NAMES.app, data: Buffer.concat(out), declared });
	return lyingZipOf(entries);
}
