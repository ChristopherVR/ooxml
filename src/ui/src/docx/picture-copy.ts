// Pictures through the clipboard: only the part name and relationship id of a picture are copied,
// and both mean something else in another document. A copied picture also names what its image is,
// so a paste knows whether this document has that very image; if not, it brings the image along.
// A copied equation carries its source (`equation-schema.ts`), a shape, text box, chart or linked
// picture names what was copied (`drawing-copy.ts`).
import { crc32 } from 'ooxml-core/digest';
import {
	withoutPictureImageLayer,
	type DocumentModel,
	type PendingMediaPart,
} from 'ooxml-core/docx';
import { isImportedName } from 'ooxml-core/docx/layout';
import { wholeBlockControls } from 'ooxml-core/docx/ui';
import {
	DOMSerializer,
	Fragment,
	Slice,
	type DOMOutputSpec,
	type Node as ProseMirrorNode,
} from 'prosemirror-model';
import { Plugin, TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import {
	copiedDrawing,
	copiedImage,
	copiedNotes,
	copiedParts,
	COPY_ATTRIBUTE,
	keepCopy,
	loadPasteTools,
	pasteTools,
} from './copied-parts';
import { copyDrawing, DRAWING, picturesIn } from './drawing-copy';
import type { PasteMedia } from './drawing-paste';
import { blockClipboardSpecs } from './paragraph-clipboard';
import { tableClipboardSpecs } from './table-clipboard';
import { equationClipboardSpec } from './equation-schema';
import { translate, type EditorLocale } from './localization';
import { PICTURE_TYPES } from './picture-commands';
import { schema } from './schema';
import { pasteReferences } from './word-paste';

export interface PictureCopyHost {
	media(partName: string): Uint8Array | undefined;
	newMediaPartName(contentType: string): string;
	stageMedia(partName: string, part: PendingMediaPart): void;
	pendingMedia: Map<string, PendingMediaPart>;
	/** What stands for the open document: another one once another is loaded. */
	source(): object;
	/** What is shown is imported content, which has styles, lists and notes of its own. */
	imported?: boolean;
	model(): DocumentModel;
	locale(): EditorLocale;
	reportError(error: Error): void;
}

const stamp = (bytes: Uint8Array) => `${crc32(bytes) >>> 0}-${bytes.length}`;

export function pictureCopyPlugin(host: PictureCopyHost): Plugin {
	const base = DOMSerializer.fromSchema(schema);
	let copy: ReturnType<typeof keepCopy> | undefined;
	let wholeControls: ReadonlySet<string> = new Set();
	/** Keeps the image of `partName` for a paste, and names it. */
	const keep = (partName: string): string | undefined => {
		const bytes = partName ? host.media(partName) : undefined;
		if (!bytes) return undefined;
		const mark = stamp(bytes);
		copy?.parts.images.set(mark, bytes);
		return mark;
	};
	const image = (node: ProseMirrorNode) => {
		const spec = base.nodes.image!(node);
		const [tag, attributes, ...content] = spec as unknown as readonly [
			string,
			Record<string, string>,
			...unknown[],
		];
		const drawing = copy && copyDrawing(node, copy.parts, keep);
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
		const bytes = copiedImage(mark);
		if (!bytes) return undefined;
		// Pasted again, it is the image that is here already.
		for (const [name, part] of host.pendingMedia) if (part.bytes === bytes) return name;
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
	const media: PasteMedia = { has, bring };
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
	const adoptAll = (
		fragment: Fragment,
		view: EditorView,
		lost: (reason: 'unknown' | 'unwritable') => void,
	): Fragment => {
		const nodes: ProseMirrorNode[] = [];
		fragment.forEach((node) => {
			const id = node.type === schema.nodes.image ? String(node.attrs.relId) : '';
			const next = id.startsWith(`${DRAWING}#`)
				? (pasteTools()?.pastedDrawing(node, copiedDrawing(id.slice(DRAWING.length + 1)), {
						view,
						model: host.model(),
						references: pasteReferences(view),
						...media,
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
	const serializer = new DOMSerializer(
		{
			...blockClipboardSpecs(
				{ ...base.nodes, ...tableClipboardSpecs(base.nodes) },
				() => wholeControls,
			),
			image,
			equation: equationClipboardSpec,
		},
		base.marks,
	);
	const serialize = serializer.serializeFragment.bind(serializer);
	serializer.serializeFragment = (fragment, options, target) => {
		const dom = serialize(fragment, options, target);
		if (!target && copy?.parts.model && dom.firstChild?.nodeType === 1)
			(dom.firstChild as Element).setAttribute(COPY_ATTRIBUTE, copy.token);
		return dom;
	};
	let dragged = false;
	/** Where a paste waits for its code, as the text changes meanwhile. */
	let waiting: { from: number; to: number } | undefined;
	const pasteWhenLoaded = (view: EditorView, html: string, event: ClipboardEvent) => {
		const { from, to } = view.state.selection;
		const at = (waiting = { from, to });
		void loadPasteTools().then(() => {
			if (waiting !== at || view.isDestroyed || !view.editable) return;
			waiting = undefined;
			const { state } = view;
			const typed = state.selection.from - at.from;
			const start = TextSelection.between(state.doc.resolve(at.from), state.doc.resolve(at.to));
			if (!state.selection.eq(start)) view.dispatch(state.tr.setSelection(start));
			view.pasteHTML(html, event);
			// The caret stays behind what was typed while the paste was waiting.
			if (typed > 0) {
				const caret = view.state.doc.resolve(view.state.selection.to + typed);
				view.dispatch(view.state.tr.setSelection(TextSelection.near(caret, -1)));
			}
		});
	};
	return new Plugin({
		pasteMedia: media,
		pasteSource: () => host.source(),
		state: {
			init: () => null,
			apply: (tr) => {
				if (waiting && tr.docChanged) {
					waiting.from = tr.mapping.map(waiting.from, -1);
					waiting.to = tr.mapping.map(waiting.to, -1);
				}
				return null;
			},
		},
		props: {
			clipboardSerializer: serializer,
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
					if (pasteTools() || !copiedParts(html)) return false;
					event.preventDefault();
					pasteWhenLoaded(view, html, event);
					return true;
				},
			},
			transformCopied: (slice, view) => {
				copy = keepCopy(
					dragged ? 'drag' : 'copy',
					view.state,
					host.source(),
					host.imported ? undefined : host.model(),
				);
				dragged = false;
				void loadPasteTools();
				const { parts } = copy;
				wholeControls = wholeBlockControls(parts.doc, parts.from, parts.to);
				const ids = new Set<string>();
				slice.content.descendants(({ type, attrs }) => {
					if (type === schema.nodes.noteReference) ids.add(`${attrs.kind}s ${attrs.id}`);
				});
				if (ids.size)
					for (const [kind, notes] of Object.entries(copiedNotes(parts)))
						for (const note of notes ?? [])
							if (ids.has(`${kind} ${note.id}`)) picturesIn(note.blocks, keep, parts.pictures);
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
