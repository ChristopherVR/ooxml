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
	bytesSaved: number;
	/** The run stopped before it was applied (the document moved on, or it was cancelled). */
	aborted?: boolean;
}

interface Target {
	node: ProseMirrorNode;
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
		isPictureNode(node) &&
		!node.attrs.vmlFloat &&
		!node.attrs.vmlPicture &&
		!node.attrs.svgPartName &&
		(type === 'image/png' || type === 'image/jpeg') &&
		isPlainStretch(node) &&
		!node.marks.some((mark) => mark.type.name === 'deletion')
	);
}

/** The pictures a run covers: the selected one, or every picture of the part being edited. */
export function pictureTargets(view: EditorView, onlyThisPicture: boolean): Target[] {
	if (onlyThisPicture) {
		const pos = selectedPicturePos(view.state);
		const node = pos === undefined ? undefined : view.state.doc.nodeAt(pos);
		return node ? [{ node }] : [];
	}
	const found: Target[] = [];
	view.state.doc.descendants((node) => {
		if (isPictureNode(node)) found.push({ node });
		return node.type.name !== 'image';
	});
	return found;
}

/** How many of `targets` a run would leave alone for their format alone. */
export const uncompressibleCount = (targets: readonly Target[]) =>
	targets.filter(({ node }) => !isCompressible(node)).length;

const yieldToBrowser = () => new Promise<void>((resolve) => setTimeout(resolve));

interface Rewritten {
	partName: string;
	contentType: string;
	deletedCrop: boolean;
}

/** Compresses `targets` and applies the result to `view` as one undo step. */
export async function compressPictures(
	host: PictureCompressHost,
	view: EditorView,
	targets: readonly Target[],
	choice: CompressChoice,
	signal?: AbortSignal,
): Promise<CompressReport> {
	const report: CompressReport = { compressed: 0, skipped: 0, bytesSaved: 0 };
	const groups = new Map<string, ProseMirrorNode[]>();
	for (const { node } of targets) {
		if (!isCompressible(node)) report.skipped++;
		else
			groups.set(String(node.attrs.partName), [...(groups.get(node.attrs.partName) ?? []), node]);
	}
	const rewritten = new Map<ProseMirrorNode, Rewritten>();
	let outputBytes = 0;
	let images = 0;
	const codec = host.codec?.();
	for (const [partName, nodes] of groups) {
		if (signal?.aborted) return { ...report, aborted: true };
		const bytes = host.media(partName);
		if (!bytes || images >= MAX_IMAGES || outputBytes >= MAX_OUTPUT_BYTES) {
			report.skipped += nodes.length;
			continue;
		}
		images++;
		const edges = nodes.map(crop);
		// A crop goes only when every picture using the image has the same one, as in the core.
		const deleting =
			choice.deleteCroppedAreas &&
			hasCrop(edges[0]!) &&
			edges.every((each) => sameCrop(each, edges[0]!)) &&
			edges[0]!.every((edge) => edge >= 0);
		// What the most demanding picture needs; the others get at least that much.
		let maxWidthPx = 0;
		let maxHeightPx = 0;
		nodes.forEach((node, index) => {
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
		});
		await yieldToBrowser();
		let outcome: Awaited<ReturnType<typeof compressPictureBytes>>;
		try {
			outcome = await compressPictureBytes(bytes, String(nodes[0]!.attrs.contentType), {
				target: { maxWidthPx, maxHeightPx },
				...(deleting ? { crop: edges[0]!, deleteCrop: true } : {}),
				targetPpi: choice.ppi,
				keepFormat: true,
				...(codec ? { codec } : {}),
			});
		} catch {
			outcome = { status: 'skipped', reason: 'unsupported' };
		}
		if (
			outcome.status === 'skipped' ||
			(!outcome.deletedCrop && outcome.bytes.length >= bytes.length)
		) {
			report.skipped += nodes.length;
			continue;
		}
		const name = host.newMediaPartName(outcome.mimeType);
		const part = { bytes: outcome.bytes, contentType: outcome.mimeType };
		host.stageMedia(name, part);
		host.pendingMedia.set(name, part);
		outputBytes += outcome.bytes.length;
		report.bytesSaved += Math.max(0, bytes.length - outcome.bytes.length) * nodes.length;
		report.compressed += nodes.length;
		for (const node of nodes)
			rewritten.set(node, {
				partName: name,
				contentType: outcome.mimeType,
				deletedCrop: outcome.deletedCrop,
			});
	}
	// The document may have moved on while the images were being read.
	if (host.view() !== view || view.isDestroyed || !view.editable || signal?.aborted)
		return { ...report, aborted: true };
	const history = wordYjsPluginKey.getState(view.state);
	history?.stopCapturing();
	const tr = view.state.tr;
	let applied = 0;
	view.state.doc.descendants((node, pos) => {
		const change = rewritten.get(node);
		if (change) {
			const { crop: _crop, ...fill } = pictureOf(node).pictureFill ?? { kind: 'picture' as const };
			tr.setNodeMarkup(pos, undefined, {
				...node.attrs,
				partName: change.partName,
				contentType: change.contentType,
				pictureFill: JSON.stringify(change.deletedCrop ? fill : pictureOf(node).pictureFill),
			});
			applied++;
		}
		return node.type.name !== 'image';
	});
	if (applied) {
		// Compression is not an edit to the text: it is never recorded as a tracked change.
		tr.setMeta(trackChangesPluginKey, { tracked: true });
		const { selection } = view.state;
		if (selection instanceof NodeSelection)
			tr.setSelection(NodeSelection.create(tr.doc, selection.from));
		view.dispatch(closeHistory(tr));
		history?.stopCapturing();
		host.refresh?.();
	}
	// Pictures that changed under us were not rewritten.
	report.skipped += report.compressed - applied;
	report.compressed = applied;
	return report;
}
