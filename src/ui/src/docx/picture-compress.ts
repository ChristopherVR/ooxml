// Picture Format > Compress Pictures: downsamples the pictures to a resolution and, on request,
// cuts away their cropped areas. The sizing, the codecs and the skip rules are the core's
// (`ooxml-core/opc/compress-pictures`, the same ones the package-level compressor uses); this
// module finds the pictures, gives each compressed image a part of its own (so a picture that was
// not chosen, and an undo, still have the original) and applies the result in one step.
import {
	canReplacePictureImage,
	pictureSourceMark,
	withoutPictureImageLayer,
	type DocumentModel,
	type InlineImage,
	type PendingMediaPart,
} from 'ooxml-core/docx';
import { trackChangesPluginKey, wordYjsPluginKey } from 'ooxml-core/docx/ui';
import { keepsPictureLayer } from 'ooxml-core/drawingml/picture-look';
import {
	compressPictureBytes,
	pictureTargetPixels,
	type PictureCropEdges,
} from 'ooxml-core/opc/compress-pictures';
import { closeHistory } from 'prosemirror-history';
import { NodeSelection } from 'prosemirror-state';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { EditorView } from 'prosemirror-view';
import type { PictureCodec } from './canvas-raster-codec';
import {
	collectStoryPictures,
	picturesOutsideText,
	type StoryPictures,
	type StoryWrites,
} from './picture-compress-stories';
import { isPictureNode, pictureOf, selectedPicturePos } from './picture-format-commands';
import {
	canReplaceImage,
	editableTargets,
	locatePicture,
	sourceAttrs,
	type PictureTarget,
} from './picture-image-edit';

/** Word's resolutions: HD, Print, Web and E-mail. */
export const COMPRESS_PPI = [330, 220, 150, 96] as const;
export const DEFAULT_COMPRESS_PPI = 220;
/** At most this many different images, and this many output bytes, per run. */
const MAX_IMAGES = 200;
const MAX_OUTPUT_BYTES = 64 * 1024 * 1024;
const PX_PER_INCH = 96;

export interface PictureCompressHost {
	view(): EditorView | undefined;
	media(partName: string): Uint8Array | undefined;
	newMediaPartName(contentType: string): string;
	stageMedia(partName: string, part: PendingMediaPart): void;
	pendingMedia: Map<string, PendingMediaPart>;
	codec?(): PictureCodec | undefined;
	/** The whole document, for a run that is not for one picture; without it only `view` is covered. */
	document?: {
		view(): EditorView | undefined;
		model(): DocumentModel;
		canEditStories(): boolean;
		writes: StoryWrites;
		/** Ends the editing of a header, footer, note or text box, whose text the run may rewrite. */
		closeStory(): void;
	};
	refresh?(): void;
}

export interface CompressChoice {
	ppi: number;
	onlyThisPicture: boolean;
	deleteCroppedAreas: boolean;
}

export interface CompressReport {
	/** Pictures that now show a compressed image. */
	compressed: number;
	/** Pictures left as they were: other formats, already small, or too large to read. */
	skipped: number;
	/** How many of the skipped ones the user may not edit (protection, a locked control). */
	refused: number;
	/** What the document shrinks by: nothing for an image that another picture still shows. */
	bytesSaved: number;
	/** What kept a compressed image out of the document, such as a room that takes none. */
	error?: Error;
	/** The run stopped before it was applied (the document moved on, or it was cancelled). */
	aborted?: boolean;
}

const crop = (image: InlineImage): PictureCropEdges => {
	const edges = image.pictureFill?.crop ?? {};
	return [edges.cropLeft ?? 0, edges.cropTop ?? 0, edges.cropRight ?? 0, edges.cropBottom ?? 0];
};
const hasCrop = (edges: PictureCropEdges) => edges.some((edge) => edge !== 0);
const sameCrop = (a: PictureCropEdges, b: PictureCropEdges) => a.every((edge, i) => edge === b[i]);

/** A picture stretched over its frame: a tiled fill or an offset fill rectangle is not. */
function isPlainStretch(image: InlineImage): boolean {
	const layout = image.pictureFill?.layout;
	if (!layout) return true;
	const insets = layout.fillRect ? Object.values(layout.fillRect) : [];
	return !layout.tile && insets.every((inset) => !inset);
}

/** Whether the picture can be rewritten at all (a tiled fill or an SVG original cannot). */
function isCompressible(image: InlineImage): boolean {
	const type = String(image.contentType).toLowerCase();
	return (
		canReplacePictureImage(image) &&
		!image.svgPartName &&
		(type === 'image/png' || type === 'image/jpeg') &&
		isPlainStretch(image)
	);
}

/** Whether the picture has an original kept beside it (its own look or one from Word). */
export const keepsOriginal = ({ pictureFill }: InlineImage): boolean =>
	Boolean(pictureFill?.layer) || keepsPictureLayer(pictureFill?.effects ?? []);

/** The pictures a run covers: the selected one, or every picture of the part being edited. */
export function pictureTargets(view: EditorView, onlyThisPicture: boolean): PictureTarget[] {
	if (onlyThisPicture) {
		const pos = selectedPicturePos(view.state);
		const node = pos === undefined ? undefined : view.state.doc.nodeAt(pos);
		return node ? [{ node, pos: pos! }] : [];
	}
	const found: PictureTarget[] = [];
	view.state.doc.descendants((node, pos) => {
		if (isPictureNode(node)) found.push({ node, pos });
		return node.type.name !== 'image';
	});
	return found;
}

/** What a run would do with `targets`: compress, leave for their format, or not be allowed to. */
export function planCompression(view: EditorView, targets: readonly PictureTarget[]) {
	const suitable = targets.filter(
		({ node }) => canReplaceImage(node) && isCompressible(pictureOf(node)),
	);
	const compress = editableTargets(view.state, suitable);
	return {
		compress,
		unsuitable: targets.length - suitable.length,
		refused: suitable.length - compress.length,
	};
}

const yieldToBrowser = () => new Promise<void>((resolve) => setTimeout(resolve));

/** What a run on the whole document reaches beyond `view`'s own text, when `view` is the body. */
export function outsidePictures(
	host: PictureCompressHost,
	view: EditorView,
	onlyThisPicture: boolean,
): (StoryPictures & { compress: InlineImage[]; unsuitable: number }) | undefined {
	const whole = host.document;
	if (onlyThisPicture || !whole || whole.view() !== view) return undefined;
	const found = collectStoryPictures(
		view.state,
		whole.model(),
		whole.canEditStories(),
		whole.writes,
	);
	const compress = found.images.filter(isCompressible);
	return { ...found, compress, unsuitable: found.images.length - compress.length };
}

interface Group {
	targets: PictureTarget[];
	images: InlineImage[];
}

interface Rewritten extends Group {
	part: PendingMediaPart;
	deletedCrop: boolean;
	/** The part they showed, and the size of its image. */
	partName: string;
	before: number;
}

/** `image` showing its compressed part. */
function compressed(image: InlineImage, name: string, result: Rewritten): InlineImage {
	// The untouched image behind a baked look goes too: it is what compressing is meant to save.
	const whole = withoutPictureImageLayer(image.pictureFill ?? { kind: 'picture' });
	const { crop: _crop, ...fill } = whole;
	return {
		...image,
		...pictureSourceMark(image),
		partName: name,
		contentType: result.part.contentType,
		pictureFill: result.deletedCrop ? fill : whole,
	};
}

/** Compresses `targets` of the present document and applies the result as one undo step. */
export async function compressPictures(
	host: PictureCompressHost,
	view: EditorView,
	targets: readonly PictureTarget[],
	choice: CompressChoice,
	signal?: AbortSignal,
): Promise<CompressReport> {
	const { doc } = view.state;
	const plan = planCompression(view, targets);
	const outside = outsidePictures(host, view, choice.onlyThisPicture);
	const refused = plan.refused + (outside?.refused ?? 0);
	const report: CompressReport = {
		compressed: 0,
		skipped: plan.unsuitable + (outside?.unsuitable ?? 0) + refused,
		refused,
		bytesSaved: 0,
	};
	const groups = new Map<string, Group>();
	const groupOf = (partName: string) => {
		const group = groups.get(partName) ?? { targets: [], images: [] };
		groups.set(partName, group);
		return group;
	};
	for (const target of plan.compress)
		groupOf(String(target.node.attrs.partName)).targets.push(target);
	for (const image of outside?.compress ?? []) groupOf(image.partName).images.push(image);
	const rewritten: Rewritten[] = [];
	let outputBytes = 0;
	const codec = host.codec?.();
	for (const [partName, group] of groups) {
		const count = group.targets.length + group.images.length;
		const bytes = host.media(partName);
		if (!bytes || rewritten.length >= MAX_IMAGES || outputBytes >= MAX_OUTPUT_BYTES) {
			report.skipped += count;
			continue;
		}
		await yieldToBrowser();
		if (signal?.aborted) return { ...report, aborted: true };
		const pictures = [...group.targets.map(({ node }) => pictureOf(node)), ...group.images];
		const outcome = await compressGroup(bytes, pictures, choice, codec);
		if (!outcome) {
			report.skipped += count;
			continue;
		}
		outputBytes += outcome.part.bytes.length;
		rewritten.push({ ...outcome, ...group, partName, before: bytes.length });
	}
	// The document may have moved on while the images were being read.
	if (host.view() !== view || view.isDestroyed || !view.editable || signal?.aborted)
		return { ...report, aborted: true };
	const tr = view.state.tr;
	// Nothing is staged or changed when a story was edited meanwhile.
	if (outside && !outside.write(view.state.tr, view.state, new Map()))
		return { ...report, aborted: true };
	const added = new Map<string, Rewritten>();
	const inStories = new Map<InlineImage, InlineImage>();
	for (const result of rewritten) {
		const present = result.targets.flatMap((target) => {
			const pos = locatePicture(target, doc, view.state.doc);
			return pos === undefined ? [] : [{ node: target.node, pos }];
		});
		const allowed = editableTargets(view.state, present);
		report.refused += present.length - allowed.length;
		report.skipped += result.targets.length - allowed.length;
		const { images } = result;
		if (!allowed.length && !images.length) continue;
		// Published only now, so that a run that stopped leaves no image in a shared document.
		let name: string;
		try {
			name = host.newMediaPartName(result.part.contentType);
			host.stageMedia(name, result.part);
		} catch (cause) {
			report.error ??= cause instanceof Error ? cause : new Error(String(cause));
			report.skipped += allowed.length + images.length;
			continue;
		}
		host.pendingMedia.set(name, result.part);
		added.set(name, { ...result, targets: allowed });
		for (const { node, pos } of allowed) {
			const next = compressed(pictureOf(node), name, result);
			tr.setNodeMarkup(pos, undefined, {
				...node.attrs,
				...sourceAttrs(node),
				partName: name,
				contentType: next.contentType,
				pictureFill: JSON.stringify(next.pictureFill),
			});
		}
		for (const image of images) inStories.set(image, compressed(image, name, result));
	}
	if (!added.size) return report;
	if (inStories.size) outside!.write(tr, view.state, inStories);
	const history = wordYjsPluginKey.getState(view.state);
	history?.stopCapturing();
	// Compression is not an edit to the text: it is never recorded as a tracked change.
	tr.setMeta(trackChangesPluginKey, { tracked: true });
	const { selection } = view.state;
	if (selection instanceof NodeSelection)
		tr.setSelection(NodeSelection.create(tr.doc, selection.from));
	view.dispatch(closeHistory(tr));
	history?.stopCapturing();
	host.refresh?.();
	countApplied(host, view.state.doc, added, report, Boolean(outside));
	return report;
}

/** Counts what the document shows now, which is what was applied, whatever was asked for. */
function countApplied(
	host: PictureCompressHost,
	doc: ProseMirrorNode,
	added: ReadonlyMap<string, Rewritten>,
	report: CompressReport,
	whole: boolean,
): void {
	const shown = new Map<string, number>();
	const count = (partName: unknown) => {
		if (partName) shown.set(String(partName), (shown.get(String(partName)) ?? 0) + 1);
	};
	doc.descendants((node) => count(node.attrs.partName));
	if (whole && host.document)
		for (const { partName } of picturesOutsideText(doc, host.document.model())) count(partName);
	for (const [name, { targets, images, part, partName, before }] of added) {
		const asked = targets.length + images.length;
		const applied = Math.min(asked, shown.get(name) ?? 0);
		report.compressed += applied;
		report.skipped += asked - applied;
		report.refused += asked - applied;
		if (applied && !shown.has(partName))
			report.bytesSaved += Math.max(0, before - part.bytes.length);
	}
}

/** Compresses the image that the pictures of `group` share, or undefined when it stays as it is. */
async function compressGroup(
	bytes: Uint8Array,
	group: readonly InlineImage[],
	choice: CompressChoice,
	codec: PictureCodec | undefined,
): Promise<{ part: PendingMediaPart; deletedCrop: boolean } | undefined> {
	const edges = group.map(crop);
	// A crop goes only when every picture using the image has the same one, as in the core.
	const deleting =
		choice.deleteCroppedAreas &&
		hasCrop(edges[0]!) &&
		edges.every((each) => sameCrop(each, edges[0]!));
	// What the most demanding picture needs; the others get at least that much.
	let maxWidthPx = 0;
	let maxHeightPx = 0;
	for (const [index, { widthPx, heightPx }] of group.entries()) {
		const target = pictureTargetPixels(
			{
				widthInches: widthPx / PX_PER_INCH,
				heightInches: heightPx / PX_PER_INCH,
			},
			hasCrop(edges[index]!) ? edges[index] : undefined,
			choice.ppi,
			deleting,
		);
		maxWidthPx = Math.max(maxWidthPx, target.maxWidthPx);
		maxHeightPx = Math.max(maxHeightPx, target.maxHeightPx);
	}
	try {
		const outcome = await compressPictureBytes(bytes, String(group[0]!.contentType), {
			target: { maxWidthPx, maxHeightPx },
			...(deleting ? { crop: edges[0]!, deleteCrop: true } : {}),
			targetPpi: choice.ppi,
			keepFormat: true,
			...(codec ? { codec } : {}),
		});
		if (outcome.status === 'skipped') return undefined;
		return {
			part: { bytes: outcome.bytes, contentType: outcome.mimeType },
			deletedCrop: outcome.deletedCrop,
		};
	} catch {
		return undefined;
	}
}
