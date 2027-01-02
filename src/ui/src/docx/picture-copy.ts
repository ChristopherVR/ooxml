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
import { inlineNodeRun, isKeptDrawing, isRepeatable, wholeBlockControls } from 'ooxml-core/docx/ui';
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
	copiedMedia,
	copiedNotes,
	copyOrigin,
	isCarrying,
	COPY_ATTRIBUTE,
	COPY_FORMAT,
	keepCopy,
	pasteTools,
	type CopiedParts,
} from './copied-parts';
import { loadPasteTools } from './paste-tools';
import { copyDrawing, DRAWING, picturesIn } from './drawing-copy';
import type { WriteDrawings } from './drawing-carry';
import type { PasteMedia } from './drawing-paste';
import { blockClipboardSpecs } from './paragraph-clipboard';
import { tableClipboardSpecs } from './table-clipboard';
import { equationClipboardSpec } from './equation-schema';
import { translate, type EditorLocale } from './localization';
import { PICTURE_TYPES } from './picture-commands';
import { schema } from './schema';
import { pasteReferences } from './word-paste';
import { waitingPastes } from './waiting-pastes';

export interface PictureCopyHost {
	media(partName: string): Uint8Array | undefined;
	newMediaPartName(contentType: string): string;
	stageMedia(partName: string, part: PendingMediaPart): void;
	pendingMedia: Map<string, PendingMediaPart>;
	/** What stands for the open document: another one once another is loaded. */
	source(): object;
	/** What is shown is imported content, which has styles, lists and notes of its own. */
	imported?: boolean;
	/** A copy may bring what its text names into another window, and take it from one. */
	sharesCopies?(): boolean;
	/** Saves drawings of the document as it is now; undefined for what has no file to save. */
	drawingsWriter?(): WriteDrawings | undefined;
	model(): DocumentModel;
	locale(): EditorLocale;
	reportError(error: Error): void;
}

/** Milliseconds until a selected drawing is prepared for a copy; longer while it is worked on. */
const AFTER_SELECTION = 300;
const AFTER_EDIT = 1500;

const stamp = (bytes: Uint8Array) => `${crc32(bytes) >>> 0}-${bytes.length}`;

export function pictureCopyPlugin(host: PictureCopyHost): Plugin {
	const base = DOMSerializer.fromSchema(schema);
	const sharesCopies = () => host.sharesCopies?.() ?? false;
	const pasted = copiedMedia(sharesCopies);
	let copy: ReturnType<typeof keepCopy> | undefined;
	let copied: Slice | undefined;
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
	const bring = (
		partName: string,
		contentType: string,
		mark: string,
		from?: CopiedParts,
	): string | undefined => {
		const bytes = from ? from.images.get(mark) : pasted.image(mark);
		if (!bytes || !/^image\/[\w.+-]+$/.test(contentType)) return undefined;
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
	const media: PasteMedia = {
		has,
		bring,
		keep: (parts) => {
			for (const [name, part] of parts) {
				if (!part.drawing) host.stageMedia(name, part);
				host.pendingMedia.set(name, part);
			}
		},
	};
	/** The pasted picture as this document can show and save it, or undefined. */
	const adopt = (node: ProseMirrorNode): ProseMirrorNode | undefined => {
		if (!pasted.canUse()) return undefined;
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
				? (pasteTools()?.pastedDrawing(node, pasted.drawing(id.slice(DRAWING.length + 1)), {
						view,
						model: host.model(),
						source: host.source(),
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
	const reportMissing = (unwritable: boolean) =>
		host.reportError(
			new Error(
				translate(
					host.locale(),
					unwritable
						? 'A drawing could not be pasted: this editor cannot make a complete copy of it.'
						: 'A picture could not be pasted: copy it again.',
				),
			),
		);
	/** Whether `content` has a drawing that is only in the file once (`isRepeatable`). */
	const holdsSingleDrawing = (content: Fragment): boolean => {
		let found = false;
		content.descendants((node) => {
			const image = inlineNodeRun(node)?.image;
			found ||= Boolean(image && isKeptDrawing(image) && !isRepeatable(image));
			return !found;
		});
		return found;
	};
	let dragged = false;
	const waiting = waitingPastes({
		source: () => host.source(),
		incomplete: () =>
			host.reportError(
				new Error(
					translate(
						host.locale(),
						'Notes, comments and pictures could not be pasted: check your network connection, then paste again.',
					),
				),
			),
	});
	/** Whether the code of a paste was asked for ahead of it. */
	let asked = false;
	return new Plugin({
		// Notes can be transformed after the drawing pass has finished. Use their own copy.
		pasteMedia: (from: CopiedParts): PasteMedia => ({
			...media,
			bring: (name, type, mark) => bring(name, type, mark, from),
		}),
		pasteSource: () => host.source(),
		sharesCopies,
		state: {
			init: () => null,
			apply: (tr) => {
				waiting.follow(tr);
				return null;
			},
		},
		view: (view) => {
			// After ProseMirror's own listener, which writes the text and the HTML.
			const send = (event: ClipboardEvent) => {
				const text =
					event.defaultPrevented && copy && copied && sharesCopies()
						? pasteTools()?.packCopy(copy.parts, copied)
						: undefined;
				copied = undefined;
				if (text) event.clipboardData?.setData(COPY_FORMAT, text);
			};
			const events = ['copy', 'cut'] as const;
			// The event of a copy does not wait: a drawing that another window needs with its parts is
			// prepared when it has been selected for a moment.
			let soon: ReturnType<typeof setTimeout> | undefined;
			const prepare = () => {
				const { doc, selection } = view.state;
				const write = sharesCopies() && host.drawingsWriter?.();
				if (!write || selection.empty) return;
				const nodes: ProseMirrorNode[] = [];
				doc.nodesBetween(selection.from, selection.to, (node) => void nodes.push(node));
				pasteTools()?.carryNodes(nodes, write);
			};
			for (const type of events) view.dom.addEventListener(type, send);
			return {
				destroy: () => {
					clearTimeout(soon);
					for (const type of events) view.dom.removeEventListener(type, send);
				},
				// Text is selected before it is copied: the code for that is then there. Offline, only a
				// copy or a paste asks for it again.
				update: ({ state }, before) => {
					const isEdit = !state.doc.eq(before.doc);
					if (isEdit || !state.selection.eq(before.selection)) {
						clearTimeout(soon);
						soon = state.selection.empty
							? undefined
							: setTimeout(prepare, isEdit ? AFTER_EDIT : AFTER_SELECTION);
					}
					if (asked || state.selection.empty) return;
					asked = true;
					void loadPasteTools();
				},
			};
		},
		props: {
			clipboardSerializer: serializer,
			// What is dragged is written like a copy, but the clipboard still holds the last one.
			handleDOMEvents: {
				dragstart: () => {
					dragged = true;
					return false;
				},
				// Pasted at once after the first copy, or from another window: when it is ready.
				paste: (view, event) => {
					if (!view.editable) return false;
					const html = event.clipboardData?.getData('text/html') ?? '';
					const origin = copyOrigin(view, html);
					const sent =
						origin === 'clipboard' ? event.clipboardData?.getData(COPY_FORMAT) : undefined;
					const isReady = () => pasteTools() && !isCarrying(html, host.source());
					if (!sent && (origin !== 'known' || isReady())) return false;
					event.preventDefault();
					waiting.paste(view, html, event, sent);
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
				copied = slice;
				const { parts } = copy;
				const write = host.imported ? undefined : host.drawingsWriter?.();
				const loaded = loadPasteTools();
				if (write) {
					let run: Promise<void> | undefined;
					parts.carry = () =>
						(run ??= loaded.then(async (tools) => {
							// Offline: the next paste tries again.
							if (!tools) return void (run = undefined);
							await tools.carryParts(parts, write);
							delete parts.carry;
						}));
					// Once the drawings in it have been noted.
					void loaded.then(() => parts.carry?.());
				}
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
			handleDrop: (_view, _event, slice, moved) => {
				if (moved || !holdsSingleDrawing(slice.content)) return false;
				reportMissing(true);
				return true;
			},
			transformPastedHTML: pasted.from,
			transformPasted: (slice, view, plain) => {
				try {
					if (!view.editable) return slice;
					if (plain || view.dragging) pasted.clear();
					const missing = new Set<'unknown' | 'unwritable'>();
					const content = adoptAll(slice.content, view, (reason) => missing.add(reason));
					if (missing.size) reportMissing(missing.has('unwritable'));
					return missing.size || !content.eq(slice.content)
						? new Slice(content, slice.openStart, slice.openEnd)
						: slice;
				} finally {
					pasted.clear();
				}
			},
		},
	});
}
