import type { VisioEdit } from './edit-commands';
import type { VisioPackage } from './package';

/** Which edits concern data graphics. This part is loaded with the editor, the rest when needed. */

/** Edits that act on a shape as it is without its callouts. */
export const ON_SHAPE = new Set<VisioEdit['type']>([
	'resize-shape',
	'flip-shape',
	'change-shape',
	'reorder-shape',
	'set-sheet-cell',
	'insert-sheet-row',
	'delete-sheet-row',
	'set-control',
]);
/** Edits that move a whole group, which would have to prove the shapes of every graphic in it. */
export const ON_GROUP = new Set<VisioEdit['type']>(['move-shape', 'rotate-shape']);

/** Edit types that can change what a callout shows, or the size of the shape it stands beside. */
const CHANGES = new Set([
	'set-shape-data',
	'resize-shape',
	'set-sheet-cell',
	'set-page-cell',
	'set-document-cell',
	'insert-sheet-row',
	'delete-sheet-row',
	'set-control',
	// A shape can take its size from its text.
	'format-text',
	'replace-plain-text',
	'replace-text-ranges',
	'import-data-recordset',
	'link-data-rows',
	'unlink-data-rows',
	'refresh-data-recordset',
	'delete-data-recordset',
]);
export const changesDataGraphicValues = (type: string): boolean => CHANGES.has(type);

const ON_SELECTION = new Set<VisioEdit['type']>([
	'group-shapes',
	'ungroup-shape',
	'assign-layers',
	'delete-shape',
	'duplicate-shapes',
]);

const utf8 = new TextDecoder();

/** Conservative byte check: false guarantees no native data graphic exists in this page XML. */
export function bytesMayHaveDataGraphic(bytes: Uint8Array): boolean {
	if (bytes.length < 18) return false;
	// Non-UTF-8 (e.g. UTF-16 BOM or NUL-interleaved) falls back to full XML inspection.
	if (
		(bytes[0] === 0xfe && bytes[1] === 0xff) ||
		(bytes[0] === 0xff && bytes[1] === 0xfe) ||
		bytes[0] === 0 ||
		bytes[1] === 0
	)
		return true;
	const text = utf8.decode(bytes);
	return text.includes('visDGDisplayFormat') || text.includes('&#');
}

const STANDARD_NON_PAGE_XML =
	/^(\[Content_Types\]\.xml|docProps\/|visio\/(?:masters\/|theme\/|data\/|document\.xml$|windows\.xml$|comments\.xml$|pages\/pages\.xml$))/i;

/** Whether a package can hold a data graphic: read from the bytes of its pages, not parsed. */
export async function mayHaveDataGraphic(pkg: VisioPackage): Promise<boolean> {
	for (const path of pkg.paths())
		if (
			/\.xml$/i.test(path) &&
			!STANDARD_NON_PAGE_XML.test(path) &&
			bytesMayHaveDataGraphic(await pkg.readBytes(path))
		)
			return true;
	return false;
}

/** Whether graphics have to be taken off for these edits, or come with what they paste. */
export async function reachesDataGraphics(
	edits: readonly VisioEdit[],
	pkg: VisioPackage | undefined,
): Promise<boolean> {
	if (edits.some((edit) => edit.type === 'paste-shapes' && edit.clipboard.graphics?.length))
		return true;
	return (
		edits.some(({ type }) => ON_SHAPE.has(type) || ON_GROUP.has(type) || ON_SELECTION.has(type)) &&
		(!pkg || (await mayHaveDataGraphic(pkg)))
	);
}
