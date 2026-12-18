// Picture Format > Change Picture: the selected picture shows another image and keeps the rest of
// its drawing (see `replacePictureImage` in the core for what Word keeps and how the size follows).
// The new image is read and checked first (type by content, bytes and pixels bounded); the editor
// may have moved on by then, so the edit applies only to the same picture in the same document.
import { replacePictureImage } from 'ooxml-core/docx';
import { CONTROL_EDIT_META, wordYjsPluginKey } from 'ooxml-core/docx/ui';
import { inspectRasterImage, RASTER_IMAGE_LIMITS } from 'ooxml-core/drawingml';
import type { DocumentModel, PendingMediaPart } from 'ooxml-core/docx';
import { closeHistory } from 'prosemirror-history';
import { NodeSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { pictureSize, readBytes } from './picture-commands';
import { pictureOf, selectedPicturePos } from './picture-format-commands';
import {
	canReplaceImage,
	editableTargets,
	locatePicture,
	showRefusal,
	sourceAttrs,
} from './picture-image-edit';
import { selectedPictureControl } from './repeating-item-state';
import { translate, type EditorLocale } from './localization';

export interface PictureChangeHost {
	view(): EditorView | undefined;
	locale(): EditorLocale;
	/** The document's protection, to name it when it is what refuses the command. */
	protection(): DocumentModel['protection'];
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

/** The run format of a picture in a control, the control no longer showing its placeholder. */
function filledFormat(json: string): string {
	const format = JSON.parse(json);
	const { showingPlaceholder: _empty, ...contentControl } = format.contentControl;
	return JSON.stringify({ ...format, contentControl });
}

/**
 * Changes the picture selected in `chosen`, the editor as it was when the user gave the command, to
 * `source`; false when nothing changed.
 */
export async function changePicture(
	host: PictureChangeHost,
	source: Blob,
	chosen = host.view()?.state,
): Promise<boolean> {
	const view = host.view();
	if (!view || !chosen || view.isDestroyed) return false;
	const locale = host.locale();
	const pos = selectedPicturePos(chosen);
	if (pos === undefined || !view.editable) return false;
	const { doc } = chosen;
	const target = { node: doc.nodeAt(pos)!, pos };
	const { node } = target;
	if (!canReplaceImage(node)) return false;
	const refused = async () => {
		await showRefusal(view, host.protection(), locale);
		return false;
	};
	try {
		if (!editableTargets(chosen, [target]).length) return await refused();
		const next = await readReplacement(source, locale);
		// Another document, the editor gone, or the selection moved to another picture meanwhile.
		if (host.view() !== view || view.isDestroyed || !view.editable) return false;
		const at = locatePicture(target, doc, view.state.doc);
		const { selection } = view.state;
		if (at === undefined || !(selection instanceof NodeSelection) || selection.from !== at)
			return false;
		if (!editableTargets(view.state, [{ node, pos: at }]).length) return await refused();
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
		// The picture of an empty picture control is the prompt to choose one, not content: it is no
		// revision, and the control is no longer empty.
		const prompt = selectedPictureControl(view.state)?.showingPlaceholder;
		const tr = view.state.tr.setNodeMarkup(at, undefined, {
			...node.attrs,
			...sourceAttrs(node),
			partName,
			contentType: image.contentType,
			svgPartName: null,
			widthPx: image.widthPx,
			heightPx: image.heightPx,
			pictureFill: JSON.stringify(image.pictureFill),
			...(prompt && { format: filledFormat(String(node.attrs.format)) }),
		});
		if (prompt) tr.setMeta(CONTROL_EDIT_META, true);
		view.dispatch(closeHistory(tr));
		// With track changes on, the old picture stays as a deletion beside the new, inserted one.
		let shown: number | undefined;
		view.state.doc.descendants((child, childPos) => {
			if (child.attrs.partName === partName) shown = childPos;
			return shown === undefined;
		});
		if (shown === undefined) return await refused();
		view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, shown)));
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

export async function changePictureFromClipboard(
	host: PictureChangeHost,
	chosen = host.view()?.state,
): Promise<boolean> {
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
	return changePicture(host, blob, chosen);
}
