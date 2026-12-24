/** Recognising the media that a newer version of the open file has in common with it. */
import type { ElementCopySource, PptxHandler } from 'ooxml-core/pptx';

import { createPictureLookup, type PartArchive } from '../../core/core/runtime/shared-pictures';

const archive = (source: ElementCopySource): PartArchive => ({
	file: (part) => (Object.hasOwn(source.files, part) ? (source.files[part] ?? null) : null),
});

/**
 * Finds the URL by which the open deck already plays what is `part` in another version, also when
 * that version gives the part another name.
 */
export function createPartLookup(
	open: PptxHandler,
	urls: ReadonlyMap<string, string>,
): (version: PptxHandler) => (part: string) => string | undefined {
	const source = open.copySource();
	const find = source && createPictureLookup({ zip: archive(source), urls });
	return (version) => {
		const other = find && version.copySource();
		const zip = other && archive(other);
		return (part) => zip && find!(zip, part);
	};
}
