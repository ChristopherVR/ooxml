// Picture Format > Compress Pictures: downsamples the pictures to a resolution and, on request,
// cuts away their cropped areas. The sizing, the codecs and the skip rules are the core's
// (`ooxml-core/opc/compress-pictures`, the same ones the package-level compressor uses); this
// module finds the pictures, gives each compressed image a part of its own (so a picture that was
// not chosen, and an undo, still have the original) and applies the result in one step.
import type { PendingMediaPart } from 'ooxml-core/docx';
import { trackChangesPluginKey, wordYjsPluginKey } from 'ooxml-core/docx/ui';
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

const crop = (node: ProseMirrorNode): PictureCropEdges => {
	const edges = pictureOf(node).pictureFill?.crop ?? {};
	return [edges.cropLeft ?? 0, edges.cropTop ?? 0, edges.cropRight ?? 0, edges.cropBottom ?? 0];
};
const hasCrop = (edges: PictureCropEdges) => edges.some((edge) => edge !== 0);
const sameCrop = (a: PictureCropEdges, b: PictureCropEdges) => a.every((edge, i) => edge === b[i]);

/** A picture stretched over its frame: a tiled fill or an offset fill rectangle is not. */
function isPlainStretch(node: ProseMirrorNode): boolean {
	const layout = pictureOf(node).pictureFill?.layout;
	if (!layout) return true;
	const insets = layout.fillRect ? Object.values(layout.fillRect) : [];
	return !layout.tile && insets.every((inset) => !inset);
}

/** Whether the picture can be rewritten at all (a tiled fill or an SVG original cannot). */
function isCompressible(node: ProseMirrorNode): boolean {
	const type = String(node.attrs.contentType).toLowerCase();
	return (
		canReplaceImage(node) &&
		!node.attrs.svgPartName &&
		(type === 'image/png' || type === 'image/jpeg') &&
		isPlainStretch(node)
	);
}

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
	const suitable = targets.filter(({ node }) => isCompressible(node));
	const compress = editableTargets(view.state, suitable);
	return {
		compress,
		unsuitable: targets.length - suitable.length,
		refused: suitable.length - compress.length,
	};
}

const yieldToBrowser = () => new Promise<void>((resolve) => setTimeout(resolve));

interface Rewritten {
	targets: PictureTarget[];
	part: PendingMediaPart;
	deletedCrop: boolean;
	/** The size of the image they show now. */
	before: number;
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
	const report: CompressReport = {
		compressed: 0,
		skipped: plan.unsuitable + plan.refused,
		refused: plan.refused,
		bytesSaved: 0,
	};
	const groups = new Map<string, PictureTarget[]>();
	for (const target of plan.compress) {
		const partName = String(target.node.attrs.partName);
		groups.set(partName, [...(groups.get(partName) ?? []), target]);
	}
	const rewritten: Rewritten[] = [];
	let outputBytes = 0;
	const codec = host.codec?.();
	for (const [partName, group] of groups) {
		const bytes = host.media(partName);
		if (!bytes || rewritten.length >= MAX_IMAGES || outputBytes >= MAX_OUTPUT_BYTES) {
			report.skipped += group.length;
			continue;
		}
		await yieldToBrowser();
		if (signal?.aborted) return { ...report, aborted: true };
		const outcome = await compressGroup(bytes, group, choice, codec);
		if (!outcome) {
			report.skipped += group.length;
			continue;
		}
		outputBytes += outcome.part.bytes.length;
		rewritten.push({ ...outcome, targets: group, before: bytes.length });
	}
	// The document may have moved on while the images were being read.
	if (host.view() !== view || view.isDestroyed || !view.editable || signal?.aborted)
		return { ...report, aborted: true };
	const tr = view.state.tr;
	const added = new Map<string, Rewritten>();
	for (const result of rewritten) {
		const present = result.targets.flatMap((target) => {
			const pos = locatePicture(target, doc, view.state.doc);
			return pos === undefined ? [] : [{ node: target.node, pos }];
		});
		const allowed = editableTargets(view.state, present);
		report.refused += present.length - allowed.length;
		report.skipped += result.targets.length - allowed.length;
		if (!allowed.length) continue;
		// Published only now, so that a run that stopped leaves no image in a shared document.
		let name: string;
		try {
			name = host.newMediaPartName(result.part.contentType);
			host.stageMedia(name, result.part);
		} catch (cause) {
			report.error ??= cause instanceof Error ? cause : new Error(String(cause));
			report.skipped += allowed.length;
			continue;
		}
		host.pendingMedia.set(name, result.part);
		added.set(name, { ...result, targets: allowed });
		for (const { node, pos } of allowed) {
			const { crop: _crop, ...fill } = pictureOf(node).pictureFill ?? { kind: 'picture' as const };
			tr.setNodeMarkup(pos, undefined, {
				...node.attrs,
				...sourceAttrs(node),
				partName: name,
				contentType: result.part.contentType,
				pictureFill: JSON.stringify(result.deletedCrop ? fill : pictureOf(node).pictureFill),
			});
		}
	}
	if (!added.size) return report;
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
	countApplied(view.state.doc, added, report);
	return report;
}

/** Counts what the document shows now, which is what was applied, whatever was asked for. */
function countApplied(
	doc: ProseMirrorNode,
	added: ReadonlyMap<string, Rewritten>,
	report: CompressReport,
): void {
	const shown = new Map<string, number>();
	doc.descendants((node) => {
		const { partName } = node.attrs;
		if (partName) shown.set(partName, (shown.get(partName) ?? 0) + 1);
	});
	for (const [name, { targets, part, before }] of added) {
		const applied = Math.min(targets.length, shown.get(name) ?? 0);
		report.compressed += applied;
		report.skipped += targets.length - applied;
		report.refused += targets.length - applied;
		if (applied && !shown.has(String(targets[0]!.node.attrs.partName)))
			report.bytesSaved += Math.max(0, before - part.bytes.length);
	}
}

/** Compresses the image that the pictures of `group` share, or undefined when it stays as it is. */
async function compressGroup(
	bytes: Uint8Array,
	group: readonly PictureTarget[],
	choice: CompressChoice,
	codec: PictureCodec | undefined,
): Promise<{ part: PendingMediaPart; deletedCrop: boolean } | undefined> {
	const edges = group.map(({ node }) => crop(node));
	// A crop goes only when every picture using the image has the same one, as in the core.
	const deleting =
		choice.deleteCroppedAreas &&
		hasCrop(edges[0]!) &&
		edges.every((each) => sameCrop(each, edges[0]!));
	// What the most demanding picture needs; the others get at least that much.
	let maxWidthPx = 0;
	let maxHeightPx = 0;
	for (const [index, { node }] of group.entries()) {
		const target = pictureTargetPixels(
			{
				widthInches: Number(node.attrs.widthPx) / PX_PER_INCH,
				heightInches: Number(node.attrs.heightPx) / PX_PER_INCH,
			},
			hasCrop(edges[index]!) ? edges[index] : undefined,
			choice.ppi,
			deleting,
		);
		maxWidthPx = Math.max(maxWidthPx, target.maxWidthPx);
		maxHeightPx = Math.max(maxHeightPx, target.maxHeightPx);
	}
	try {
		const outcome = await compressPictureBytes(bytes, String(group[0]!.node.attrs.contentType), {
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
