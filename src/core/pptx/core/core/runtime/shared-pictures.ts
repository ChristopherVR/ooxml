/**
 * Pictures that two versions of one file both have.
 *
 * While a newer version of the open file is read, a picture it shares with the open one keeps the
 * URL it is already shown by. The slides that did not change are then equal, no picture is loaded a
 * second time, and what the undo steps show stays valid. A part is recognised by what the package
 * declares of its content, since Office may give the same picture another name.
 */
import type JSZip from 'jszip';
import { declaredEntrySize } from '../../../../opc/zip-limits';

/** The parts of a package. */
export interface PartArchive {
	file(part: string): JSZip.JSZipObject | null;
}

/** The pictures of an open package, by part. */
export interface PictureStore {
	readonly zip: PartArchive;
	readonly urls: ReadonlyMap<string, string>;
}

/** `undefined` for a part that was written here, whose content the archive does not declare. */
function contentKey(zip: PartArchive, part: string): string | undefined {
	const entry = zip.file(part);
	if (!entry) return undefined;
	const crc = (entry as unknown as { _data?: { crc32?: unknown } })._data?.crc32;
	const size = declaredEntrySize(entry);
	if (typeof crc !== 'number' || size === 0) return undefined;
	return `${part.slice(part.lastIndexOf('.') + 1).toLowerCase()} ${size} ${crc >>> 0}`;
}

/** Finds the URL under which `from` shows the picture that is `part` in `zip`. */
export function createPictureLookup(
	from: PictureStore,
): (zip: PartArchive, part: string) => string | undefined {
	const known = new Map<string, string>();
	for (const [part, url] of from.urls) {
		const key = contentKey(from.zip, part);
		if (key) known.set(key, url);
	}
	return (zip, part) => {
		const key = contentKey(zip, part);
		return key === undefined ? undefined : known.get(key);
	};
}
