// Embedded Office files and 3D models through the clipboard. The clipboard has only the picture of
// one: its file is kept here, so that no markup of another page can name a part of the document.
// Loaded with the first copy of one.
import { crc32 } from 'ooxml-core/digest';
import type { InlineImage, PendingMediaPart } from 'ooxml-core/docx';
import { GLB_PART_CONTENT_TYPE } from 'ooxml-core/drawingml';
import { embeddableOfficePackageFormat } from 'ooxml-core/opc';
import { Fragment, Slice, type Node } from 'prosemirror-model';
import type { InsertControllerHost } from './insert-controller';
import { newPicturePartName } from './picture-commands';

type Payload = NonNullable<InlineImage['payload']>;

interface CopiedObject {
	payload: string;
	/** What stands for the document it was copied from. */
	source: object;
	/** For a paste into another document of this page; undefined until it is read. */
	file?: Uint8Array | undefined;
}

/** The objects of the last copy that had one, by the part of the picture and what its image is. */
const copied = new Map<string, CopiedObject>();

/** The embedded file or model `partName`, inserted here or read from the document as it was loaded. */
export async function payloadBytes(
	host: InsertControllerHost,
	partName: string,
): Promise<Uint8Array | undefined> {
	const staged = host.mediaBytes?.(partName);
	const loaded = host.loadedModel?.();
	if (staged || !loaded) return staged;
	const { embeddedInDocument } = await import('ooxml-core/office-object');
	return embeddedInDocument(loaded, partName).catch(() => undefined);
}

/** Keeps the files of the objects in `slice`, which was copied from the document `source`. */
export function keepFiles(slice: Slice, source: object, host: InsertControllerHost): void {
	const found: [string, CopiedObject][] = [];
	slice.content.descendants(({ attrs }) => {
		const preview = attrs.payload && host.mediaBytes?.(attrs.partName);
		if (!preview) return;
		const object: CopiedObject = { payload: attrs.payload, source };
		// The mark that `picture-copy.ts` puts on the picture.
		found.push([`${attrs.partName}#${crc32(preview) >>> 0}-${preview.length}`, object]);
		void payloadBytes(host, (JSON.parse(attrs.payload) as Payload).partName).then((bytes) => {
			object.file = bytes;
		});
	});
	if (!found.length) return;
	copied.clear();
	for (const [key, object] of found) copied.set(key, object);
}

/** The payload of a pasted object in the document `source`, or undefined when its file is not here. */
function adopt(
	{ payload, source: from, file }: CopiedObject,
	source: object,
	host: InsertControllerHost,
	stage: (partName: string, part: PendingMediaPart) => void,
): string | undefined {
	// Two objects of one document may show one file: an edit gives the edited one its own.
	if (from === source) return payload;
	const object = JSON.parse(payload) as Payload;
	const extension = object.partName.slice(object.partName.lastIndexOf('.') + 1).toLowerCase();
	const model = object.kind === 'model3d';
	const contentType = model
		? GLB_PART_CONTENT_TYPE
		: embeddableOfficePackageFormat(extension)?.mime;
	if (!file || !contentType) return undefined;
	const picture = (host.newMediaPartName ?? newPicturePartName)('image/png');
	const stem = picture.slice(0, picture.lastIndexOf('.'));
	const partName = `${model ? stem : stem.replace('/media/', '/embeddings/')}.${extension}`;
	stage(partName, { bytes: file, contentType });
	return JSON.stringify({ ...object, partName });
}

/** `slice` with the files of the objects in it, before `picture-copy.ts` brings their pictures. */
export function withFiles(
	slice: Slice,
	source: object,
	host: InsertControllerHost,
	stage: (partName: string, part: PendingMediaPart) => void,
): Slice {
	if (!copied.size) return slice;
	const map = (fragment: Fragment): Fragment => {
		const nodes: Node[] = [];
		fragment.forEach((node) => {
			const { relId, partName, payload } = node.attrs;
			const mark = payload ? '' : String(relId ?? '').split('#')[1];
			const object = mark ? copied.get(`${partName}#${mark}`) : undefined;
			const held = object && adopt(object, source, host, stage);
			nodes.push(
				held
					? node.type.create({ ...node.attrs, payload: held }, null, node.marks)
					: node.isLeaf
						? node
						: node.copy(map(node.content)),
			);
		});
		return Fragment.from(nodes);
	};
	return new Slice(map(slice.content), slice.openStart, slice.openEnd);
}
