// Picture Format commands that need the picture's image: the look drawn into it (sharpness,
// saturation, tone, an artistic effect, Remove Background) and Reset Picture & Size. Loaded with
// the first of them. The untouched image stays in the package beside the drawn one, so each change
// starts from it again and Reset Picture brings it back. A look Word drew in a form that is not read
// here (its original is often HD Photo) is left alone: drawing over it would lose that original.
import type { InlineImage } from 'ooxml-core/docx';
import {
	bakePictureLook,
	formatPictureLook,
	rasterPhysicalHeightPt,
	type PictureLookEdit,
} from 'ooxml-core/docx/picture-look-edit';
import { inspectRasterImage } from 'ooxml-core/drawingml';
import {
	hasPictureLook,
	keepsPictureLayer,
	readPictureRasterHeader,
	type PictureLayerSettings,
} from 'ooxml-core/drawingml/picture-look';
import type { EditorState } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { bakePicture, openPicture, type BakedPicture } from '../picture-look-bake';
import type { PictureChangeHost } from './picture-change';
import type { PrintedPages } from './print-picture-preview';
import { rasterizeSvg } from '../picture-svg';
import { pictureSize, readBytes } from './picture-commands';
import { applyPicture, pictureOf, selectedPicturePos } from './picture-format-commands';
import {
	canReplaceImage,
	editableTargets,
	locatePicture,
	showRefusal,
	type PictureTarget,
} from './picture-image-edit';

export interface PictureLookHost extends PictureChangeHost {
	media(partName: string): Uint8Array | undefined;
	/** The Print Layout pages, while they are what is on screen. */
	printedPages?(): PrintedPages | undefined;
	/** File > Options > Enable Live Preview; on when unset. */
	livePreview?(): boolean;
}

/** The picture a dialog was opened for, in the document as it was then. */
export interface ChosenPicture extends PictureTarget {
	view: EditorView;
	state: EditorState;
	image: InlineImage;
}

export function chosenPicture(host: PictureLookHost): ChosenPicture | undefined {
	const view = host.view();
	const pos = view && selectedPicturePos(view.state);
	const node = pos === undefined ? undefined : view!.state.doc.nodeAt(pos);
	if (!view || !node || pos === undefined || node.attrs.vmlFloat || node.attrs.vmlPicture)
		return undefined;
	return { view, state: view.state, node, pos, image: pictureOf(node) };
}

/** What was drawn into the picture already. */
export function settingsOf(image: InlineImage): PictureLayerSettings {
	const {
		partName: _part,
		contentType: _type,
		...settings
	} = image.pictureFill?.layer ?? {
		partName: '',
		contentType: '',
	};
	return settings;
}

/** Whether the picture keeps an original from Word that this editor cannot draw from again. */
export const hasForeignLayer = ({ pictureFill }: InlineImage): boolean =>
	!pictureFill?.layer && keepsPictureLayer(pictureFill?.effects ?? []);

/** The untouched image of a picture, or undefined when a look cannot be drawn into it. */
export function untouchedImage(
	host: PictureLookHost,
	{ node, image }: ChosenPicture,
): { partName: string; contentType: string; bytes: Uint8Array } | undefined {
	if (image.svgPartName || !canReplaceImage(node) || hasForeignLayer(image)) return undefined;
	const { partName, contentType } = image.pictureFill?.layer ?? image;
	const bytes = host.media(partName);
	if (!bytes || !readPictureRasterHeader(new Uint8Array(bytes).buffer)) return undefined;
	return { partName, contentType, bytes };
}

async function draw(
	view: EditorView,
	bytes: Uint8Array,
	settings: PictureLayerSettings,
	widthPx: number,
): Promise<BakedPicture> {
	const picture = await openPicture(bytes);
	try {
		return await bakePicture(view.dom.ownerDocument, picture, settings, widthPx);
	} finally {
		picture.bitmap.close();
	}
}

export type LookOutcome = 'applied' | 'refused' | 'changed';

/**
 * Applies `edits` and, when given, a new look to the chosen picture as one step. `baked` is the
 * result when the caller has drawn it already. Nothing is staged when the picture moved on.
 */
export async function applyPictureLook(
	host: PictureLookHost,
	chosen: ChosenPicture,
	change: { settings?: PictureLayerSettings; edits?: readonly PictureLookEdit[] },
	baked?: BakedPicture,
): Promise<LookOutcome> {
	const { view, state, node, pos } = chosen;
	let { image } = chosen;
	const refused = async (): Promise<LookOutcome> => {
		await showRefusal(view, host.protection(), host.locale());
		return 'refused';
	};
	if (!editableTargets(state, [{ node, pos }]).length) return refused();
	let staged: { name: string; bytes: Uint8Array; contentType: string } | undefined;
	let settings = change.settings;
	if (settings) {
		const original = untouchedImage(host, chosen);
		if (!original) throw new Error('This picture could not be processed.');
		if (hasPictureLook(settings)) {
			const drawn = baked ?? (await draw(view, original.bytes, settings, image.widthPx));
			if (drawn.removal) settings = { ...settings, removal: drawn.removal };
			const contentType = drawn.image.type;
			staged = {
				name: host.newMediaPartName(contentType),
				bytes: await readBytes(drawn.image),
				contentType,
			};
			image = bakePictureLook(
				image,
				{ partName: staged.name, contentType },
				{ partName: original.partName, contentType: original.contentType },
				settings,
			);
		} else if (image.pictureFill?.layer) image = bakePictureLook(image, original, original, {});
	}
	image = (change.edits ?? []).reduce(formatPictureLook, image);
	// Another document, or the picture gone, while the image was drawn.
	if (host.view() !== view || view.isDestroyed || !view.editable) return 'changed';
	const at = locatePicture({ node, pos }, state.doc, view.state.doc);
	if (at === undefined || view.state.doc.nodeAt(at) !== node) return 'changed';
	if (!editableTargets(view.state, [{ node, pos: at }]).length) return refused();
	if (staged) {
		const part = { bytes: staged.bytes, contentType: staged.contentType };
		host.stageMedia(staged.name, part);
		host.pendingMedia.set(staged.name, part);
	}
	if (!applyPicture(view, at, image)) return 'changed';
	host.refresh?.();
	return 'applied';
}

/** Word's largest picture side, 22 inches. */
const MAX_SIDE_PX = 22 * 96;

/** The size of an image at 100%, in CSS pixels: its own resolution, or 96 pixels per inch. */
export async function naturalPictureSize(
	bytes: Uint8Array,
	contentType: string,
): Promise<{ widthPx: number; heightPx: number }> {
	let width: number;
	let height: number;
	if (contentType === 'image/svg+xml') ({ width, height } = await rasterizeSvg(bytes));
	else {
		try {
			({ pixelWidth: width, pixelHeight: height } = inspectRasterImage(bytes));
		} catch {
			({ width, height } = await pictureSize(new Blob([bytes.slice()], { type: contentType })));
		}
	}
	if (!(width > 0 && height > 0)) throw new Error('The size of the picture could not be read.');
	const points = rasterPhysicalHeightPt(bytes, contentType);
	const scale = points ? (points * 96) / 72 / height : 1;
	const fit = Math.min(1, MAX_SIDE_PX / (Math.max(width, height) * scale));
	return { widthPx: width * scale * fit, heightPx: height * scale * fit };
}

/** Reset Picture & Size on the selected picture. */
export async function resetPictureAndSize(host: PictureLookHost): Promise<boolean> {
	const chosen = chosenPicture(host);
	if (!chosen) return false;
	const { image } = chosen;
	const svg = image.svgPartName;
	const shown = image.pictureFill?.layer ?? image;
	const bytes = host.media(svg ?? shown.partName);
	if (!bytes) throw new Error('The size of the picture could not be read.');
	const size = await naturalPictureSize(bytes, svg ? 'image/svg+xml' : shown.contentType);
	return (await applyPictureLook(host, chosen, { edits: [{ key: 'reset', size }] })) === 'applied';
}
