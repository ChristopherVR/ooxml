// Picture Format > Change Picture: the selected picture shows another image and keeps the rest of
// its drawing (see `replacePictureImage` in the core for what Word keeps and how the size follows).
// The new image is read and checked first (type by content, bytes and pixels bounded); the editor
// may have moved on by then, so the edit applies only to the same picture in the same document.
import { replacePictureImage } from 'ooxml-core/docx';
import { editRestrictionOf, trackChangesPluginKey, wordYjsPluginKey } from 'ooxml-core/docx/ui';
import { inspectRasterImage, RASTER_IMAGE_LIMITS } from 'ooxml-core/drawingml';
import type { PendingMediaPart } from 'ooxml-core/docx';
import { closeHistory } from 'prosemirror-history';
import { NodeSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { pictureSize, readBytes } from './picture-commands';
import { pictureOf, selectedPicturePos } from './picture-format-commands';
import { translate, type EditorLocale } from './localization';

export interface PictureChangeHost {
	view(): EditorView | undefined;
	locale(): EditorLocale;
	/** The document's protection, to name it when it is what refuses the command. */
	protection(): Parameters<typeof editRestrictionOf>[0];
	newMediaPartName(contentType: string): string;
	stageMedia(partName: string, part: PendingMediaPart): void;
	pendingMedia: Map<string, PendingMediaPart>;
	reportError(error: Error): void;
	refresh?(): void;
}

/** The raster types Change Picture takes, found by content and not by the file's name or type. */
export async function readReplacement(
	source: Blob,
	locale: EditorLocale,
): Promise<{ part: PendingMediaPart; widthPx: number; heightPx: number }> {
	if (source.size > RASTER_IMAGE_LIMITS.maxImageBytes)
		throw new Error(translate(locale, 'The picture is too large to use.'));
	const bytes = await readBytes(source);
	let info: ReturnType<typeof inspectRasterImage>;
	try {
		info = inspectRasterImage(bytes);
	} catch {
		throw new Error(translate(locale, 'Choose a PNG, JPEG or GIF picture.'));
	}
	// The browser must be able to draw it too; this also rejects a file that only looks like one.
	const drawn = await pictureSize(new Blob([bytes.slice()], { type: info.mimeType }));
	return {
		part: { bytes, contentType: info.mimeType },
		widthPx: drawn.width || info.pixelWidth,
		heightPx: drawn.height || info.pixelHeight,
	};
}

/** Refuses an edit in a document that is read-only; when protection is the reason, says so. */
export function refuseRestricted(host: PictureChangeHost): false {
	if (editRestrictionOf(host.protection()))
		host.reportError(
			new Error(translate(host.locale(), 'Editing is restricted by document protection')),
		);
	return false;
}

/** Changes the selected picture to `source`; false when nothing changed. */
export async function changePicture(host: PictureChangeHost, source: Blob): Promise<boolean> {
	const view = host.view();
	if (!view || view.isDestroyed) return false;
	const locale = host.locale();
	const start = selectedPicturePos(view.state);
	if (start === undefined) return false;
	if (!view.editable) {
		if (editRestrictionOf(host.protection()))
			host.reportError(
				new Error(translate(locale, 'Editing is restricted by document protection')),
			);
		return false;
	}
	const node = view.state.doc.nodeAt(start)!;
	// A picture another author deleted is not there to change; a legacy VML picture has no blip.
	if (
		node.attrs.vmlFloat ||
		node.attrs.vmlPicture ||
		node.marks.some((m) => m.type.name === 'deletion')
	)
		return false;
	try {
		const next = await readReplacement(source, locale);
		const { selection } = view.state;
		// Another document, the editor gone, or the selection moved to something else meanwhile.
		if (
			host.view() !== view ||
			view.isDestroyed ||
			!view.editable ||
			!(selection instanceof NodeSelection) ||
			selection.node !== node
		)
			return false;
		const pos = selection.from;
		const partName = host.newMediaPartName(next.part.contentType);
		const image = replacePictureImage(pictureOf(node), {
			partName,
			contentType: next.part.contentType,
			widthPx: next.widthPx,
			heightPx: next.heightPx,
		});
		host.stageMedia(partName, next.part);
		host.pendingMedia.set(partName, next.part);
		const history = wordYjsPluginKey.getState(view.state);
		history?.stopCapturing();
		const tr = view.state.tr.setNodeMarkup(pos, undefined, {
			...node.attrs,
			partName,
			contentType: image.contentType,
			svgPartName: null,
			widthPx: image.widthPx,
			heightPx: image.heightPx,
			pictureFill: JSON.stringify(image.pictureFill),
		});
		view.dispatch(closeHistory(tr));
		// With track changes on, the old picture stays as a deletion beside the new, inserted one.
		// The new one is a picture of its own, so it no longer names the old picture's relationship.
		let shown = pos;
		view.state.doc.descendants((child, at) => {
			if (child.type.name === 'image' && child.attrs.partName === partName) shown = at;
			return child.type.name !== 'image';
		});
		const now = view.state.doc.nodeAt(shown);
		const tracked = shown !== pos;
		const fresh = view.state.tr;
		if (tracked && now)
			fresh
				.setNodeMarkup(shown, undefined, { ...now.attrs, relId: '' })
				.setMeta(trackChangesPluginKey, { tracked: true });
		view.dispatch(fresh.setSelection(NodeSelection.create(fresh.doc, shown)));
		history?.stopCapturing();
		host.refresh?.();
		return true;
	} catch (cause) {
		host.reportError(cause instanceof Error ? cause : new Error(String(cause)));
		return false;
	}
}

/** The first picture on the clipboard, or undefined when it holds none. */
export async function clipboardPicture(): Promise<Blob | undefined> {
	const items = (await navigator.clipboard?.read?.()) ?? [];
	for (const item of items) {
		const type = item.types.find((t) => /^image\/(png|jpeg|gif)$/.test(t));
		if (type) return item.getType(type);
	}
	return undefined;
}

export async function changePictureFromClipboard(host: PictureChangeHost): Promise<boolean> {
	let blob: Blob | undefined;
	try {
		blob = await clipboardPicture();
	} catch (cause) {
		host.reportError(cause instanceof Error ? cause : new Error(String(cause)));
		return false;
	}
	if (!blob) {
		host.reportError(new Error(translate(host.locale(), 'The clipboard has no picture.')));
		return false;
	}
	return changePicture(host, blob);
}
