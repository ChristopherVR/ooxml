// Pictures through the clipboard: only the part name and relationship id of a picture are copied,
// and both mean something else in another document. A copied picture also names what its image is,
// so a paste knows whether this document has that very image; if not, it brings the image along.
// A copied equation carries its source (`equation-schema.ts`).
import { crc32 } from 'ooxml-core/digest';
import { withoutPictureImageLayer, type PendingMediaPart } from 'ooxml-core/docx';
import { isImportedName } from 'ooxml-core/docx/layout';
import { DOMSerializer, Fragment, Slice, type Node as ProseMirrorNode } from 'prosemirror-model';
import { Plugin } from 'prosemirror-state';
import { equationClipboardSpec } from './equation-schema';
import { translate, type EditorLocale } from './localization';
import { PICTURE_TYPES } from './picture-commands';
import { schema } from './schema';

export interface PictureCopyHost {
	media(partName: string): Uint8Array | undefined;
	newMediaPartName(contentType: string): string;
	stageMedia(partName: string, part: PendingMediaPart): void;
	pendingMedia: Map<string, PendingMediaPart>;
	locale(): EditorLocale;
	reportError(error: Error): void;
}

const stamp = (bytes: Uint8Array) => `${crc32(bytes) >>> 0}-${bytes.length}`;
/** The images of the last copy made on this page, by stamp, for a paste into another editor. */
const copied = new Map<string, Uint8Array>();

export function pictureCopyPlugin(host: PictureCopyHost): Plugin {
	const base = DOMSerializer.fromSchema(schema);
	const image = (node: ProseMirrorNode) => {
		const spec = base.nodes.image!(node);
		const bytes = node.attrs.partName && host.media(node.attrs.partName);
		const attributes = (spec as readonly unknown[])[1] as Record<string, string>;
		if (!bytes || !attributes['data-docx-image']) return spec;
		const mark = stamp(bytes);
		copied.set(mark, bytes);
		return ['img', { ...attributes, 'data-rel-id': `${node.attrs.relId}#${mark}` }] as const;
	};
	/** The pasted picture as this document can show and save it, or undefined. */
	const adopt = (node: ProseMirrorNode): ProseMirrorNode | undefined => {
		const { relId, partName, contentType } = node.attrs;
		const [id, mark] = String(relId).split('#') as [string, string];
		const own = host.media(partName);
		const make = (attrs: object) => node.type.create({ ...node.attrs, ...attrs }, null, node.marks);
		// A picture of imported content is shown under a name the package has no part for.
		if (own && !isImportedName(partName) && stamp(own) === mark) return make({ relId: id });
		const bytes = copied.get(mark);
		if (!bytes) return undefined;
		try {
			// A type this editor does not insert itself (EMF) keeps the extension it has.
			const known = Boolean(PICTURE_TYPES[contentType]);
			const name = host.newMediaPartName(known ? contentType : 'image/png');
			const next = known
				? name
				: name.replace(/\.png$/, `.${/\.(\w{1,5})$/.exec(partName)?.[1] ?? 'bin'}`);
			const part = { bytes, contentType };
			host.stageMedia(next, part);
			host.pendingMedia.set(next, part);
			// The untouched image behind a baked look stays with the document it came from.
			const { pictureFill } = node.attrs;
			return make({
				relId: '',
				sourcePartName: null,
				partName: next,
				...(pictureFill && {
					pictureFill: JSON.stringify(withoutPictureImageLayer(JSON.parse(pictureFill))),
				}),
			});
		} catch {
			return undefined;
		}
	};
	const adoptAll = (fragment: Fragment, lost: () => void): Fragment => {
		const nodes: ProseMirrorNode[] = [];
		fragment.forEach((node) => {
			const picture = node.type === schema.nodes.image && String(node.attrs.relId).includes('#');
			const next = picture
				? adopt(node)
				: node.isLeaf
					? node
					: node.copy(adoptAll(node.content, lost));
			if (next) nodes.push(next);
			else lost();
		});
		return Fragment.from(nodes);
	};
	return new Plugin({
		props: {
			clipboardSerializer: new DOMSerializer(
				{ ...base.nodes, image, equation: equationClipboardSpec },
				base.marks,
			),
			transformCopied: (slice) => {
				copied.clear();
				return slice;
			},
			transformPasted: (slice, view) => {
				if (!view.editable) return slice;
				let missing = false;
				const content = adoptAll(slice.content, () => {
					missing = true;
				});
				if (missing)
					host.reportError(
						new Error(translate(host.locale(), 'A picture could not be pasted: copy it again.')),
					);
				return missing || !content.eq(slice.content)
					? new Slice(content, slice.openStart, slice.openEnd)
					: slice;
			},
		},
	});
}
