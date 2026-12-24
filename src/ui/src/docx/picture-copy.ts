// Pictures through the clipboard: only the part name and relationship id of a picture are copied,
// and both mean something else in another document. A copied picture also names what its image is,
// so a paste knows whether this document has that very image; if not, it brings the image along.
// A copied equation carries its source (`equation-schema.ts`), a shape, text box, chart or linked
// picture names what was copied (`drawing-copy.ts`).
import { crc32 } from 'ooxml-core/digest';
import {
	withoutPictureImageLayer,
	type DocumentModel,
	type InlineImage,
	type PendingMediaPart,
} from 'ooxml-core/docx';
import { isImportedName } from 'ooxml-core/docx/layout';
import {
	DOMSerializer,
	Fragment,
	Slice,
	type DOMOutputSpec,
	type Node as ProseMirrorNode,
} from 'prosemirror-model';
import { Plugin } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import {
	copyDrawing,
	DRAWING,
	drawingPaste,
	forgetCopiedDrawings,
	loadDrawingPaste,
} from './drawing-copy';
import { equationClipboardSpec } from './equation-schema';
import { translate, type EditorLocale } from './localization';
import { PICTURE_TYPES } from './picture-commands';
import { schema } from './schema';

export interface PictureCopyHost {
	media(partName: string): Uint8Array | undefined;
	newMediaPartName(contentType: string): string;
	stageMedia(partName: string, part: PendingMediaPart): void;
	pendingMedia: Map<string, PendingMediaPart>;
	/** What stands for the open document: another one once another is loaded. */
	source(): object;
	model(): DocumentModel;
	locale(): EditorLocale;
	reportError(error: Error): void;
}

const stamp = (bytes: Uint8Array) => `${crc32(bytes) >>> 0}-${bytes.length}`;
/** The images of the last copy made on this page, by stamp, for a paste into another editor. */
const copied = new Map<string, Uint8Array>();

export function pictureCopyPlugin(host: PictureCopyHost): Plugin {
	const base = DOMSerializer.fromSchema(schema);
	/** Keeps the image of `partName` for a paste, and names it. */
	const keep = (partName: string): string | undefined => {
		const bytes = partName ? host.media(partName) : undefined;
		if (!bytes) return undefined;
		const mark = stamp(bytes);
		copied.set(mark, bytes);
		return mark;
	};
	const image = (node: ProseMirrorNode) => {
		const spec = base.nodes.image!(node);
		const [tag, attributes, ...content] = spec as unknown as readonly [
			string,
			Record<string, string>,
			...unknown[],
		];
		const drawing = copyDrawing(node, host.source(), keep);
		if (drawing)
			return [
				tag,
				{ ...attributes, 'data-docx-image-placeholder': '1', 'data-rel-id': drawing },
				...content,
			] as unknown as DOMOutputSpec;
		const mark = attributes['data-docx-image'] && keep(node.attrs.partName);
		if (!mark) return spec;
		return ['img', { ...attributes, 'data-rel-id': `${node.attrs.relId}#${mark}` }] as const;
	};
	/** Whether this document has the image `mark` as `partName`. */
	const has = (partName: string, mark: string | undefined): boolean => {
		const own = host.media(partName);
		// A picture of imported content is shown under a name the package has no part for.
		return Boolean(own && !isImportedName(partName) && stamp(own) === mark);
	};
	/** Brings the copied image `mark` into this document; its part, or undefined. */
	const bring = (partName: string, contentType: string, mark: string): string | undefined => {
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
			return next;
		} catch {
			return undefined;
		}
	};
	/** The pasted picture as this document can show and save it, or undefined. */
	const adopt = (node: ProseMirrorNode): ProseMirrorNode | undefined => {
		const { relId, partName, contentType, pictureFill } = node.attrs;
		const [id, mark] = String(relId).split('#') as [string, string];
		const make = (attrs: object) => node.type.create({ ...node.attrs, ...attrs }, null, node.marks);
		if (has(partName, mark)) return make({ relId: id });
		const next = bring(partName, contentType, mark);
		// The untouched image behind a baked look stays with the document it came from.
		return next
			? make({
					relId: '',
					sourcePartName: null,
					partName: next,
					...(pictureFill && {
						pictureFill: JSON.stringify(withoutPictureImageLayer(JSON.parse(pictureFill))),
					}),
				})
			: undefined;
	};
	/** {@link adopt} for a picture inside a pasted text box. */
	const adoptInside = (image: InlineImage, mark: string | undefined): InlineImage | undefined => {
		const { sourcePartName: _source, svgPartName: _svg, payload, pictureFill, ...picture } = image;
		const { partName, contentType } = image;
		// Ink has no part; the others need the parts they name.
		if (!partName) return image.ink ? { ...image, relId: '' } : undefined;
		if (has(partName, mark)) return { ...image, relId: '' };
		const next = mark && !payload ? bring(partName, contentType, mark) : undefined;
		return next === undefined
			? undefined
			: {
					...picture,
					relId: '',
					partName: next,
					...(pictureFill && { pictureFill: withoutPictureImageLayer(pictureFill) }),
				};
	};
	const adoptAll = (
		fragment: Fragment,
		view: EditorView,
		lost: (reason: 'unknown' | 'unwritable') => void,
	): Fragment => {
		const nodes: ProseMirrorNode[] = [];
		fragment.forEach((node) => {
			const id = node.type === schema.nodes.image ? String(node.attrs.relId) : '';
			const next = id.startsWith(`${DRAWING}#`)
				? (drawingPaste()?.pastedDrawing(node, {
						view,
						model: host.model(),
						source: host.source(),
						picture: adoptInside,
					}) ?? 'unknown')
				: id.includes('#')
					? (adopt(node) ?? 'unknown')
					: node.isLeaf
						? node
						: node.copy(adoptAll(node.content, view, lost));
			if (typeof next === 'string') lost(next);
			else nodes.push(next);
		});
		return Fragment.from(nodes);
	};
	let dragged = false;
	return new Plugin({
		props: {
			clipboardSerializer: new DOMSerializer(
				{ ...base.nodes, image, equation: equationClipboardSpec },
				base.marks,
			),
			// What is dragged is written like a copy, but the clipboard still holds the last one.
			handleDOMEvents: {
				dragstart: () => {
					dragged = true;
					return false;
				},
				// Pasted at once after the first copy: when the code for it is there.
				paste: (view, event) => {
					if (!view.editable) return false;
					const html = event.clipboardData?.getData('text/html') ?? '';
					if (drawingPaste() || !html.includes(`data-rel-id="${DRAWING}#`)) return false;
					event.preventDefault();
					const { doc, selection } = view.state;
					// Only where it was asked for: the document may have changed or been locked since.
					void loadDrawingPaste().then(() => {
						if (view.isDestroyed || !view.editable) return;
						if (view.state.doc === doc && selection.eq(view.state.selection))
							view.pasteHTML(html, event);
					});
					return true;
				},
			},
			transformCopied: (slice) => {
				if (!dragged) {
					copied.clear();
					forgetCopiedDrawings();
				}
				dragged = false;
				return slice;
			},
			transformPasted: (slice, view) => {
				if (!view.editable) return slice;
				const missing = new Set<'unknown' | 'unwritable'>();
				const content = adoptAll(slice.content, view, (reason) => missing.add(reason));
				if (missing.size)
					host.reportError(
						new Error(
							translate(
								host.locale(),
								missing.has('unwritable')
									? 'A drawing could not be pasted: this editor cannot make a complete copy of it.'
									: 'A picture could not be pasted: copy it again.',
							),
						),
					);
				return missing.size || !content.eq(slice.content)
					? new Slice(content, slice.openStart, slice.openEnd)
					: slice;
			},
		},
	});
}
