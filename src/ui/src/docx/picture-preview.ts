// Live preview of a picture's look: what a gallery entry or a menu of the Picture Look dialog would
// do, drawn over the picture on screen while the pointer is on it. Only the picture is painted,
// without a new layout, and never on paper. No transaction is made, so nothing reaches undo,
// tracked changes, a co-author or the media that is saved. Loaded with the first preview.
import {
	bakePictureLook,
	formatPictureLook,
	type PictureLookEdit,
} from 'ooxml-core/docx/picture-look-edit';
import { hasPictureLook, type PictureLayerSettings } from 'ooxml-core/drawingml/picture-look';
import { bakePicture, openPicturePreview, type PicturePreviewCopy } from '../picture-look-bake';
import { pictureAttrs } from './picture-format-commands';
import { editableTargets, locatePicture } from './picture-image-edit';
import {
	chosenPicture,
	untouchedImage,
	type ChosenPicture,
	type PictureLookHost,
} from './picture-look';
import { pictureRepainters, type PreviewedPicture } from './picture-paint';
import { paintOnPages } from './print-picture-preview';

export interface PictureLookChange {
	settings?: PictureLayerSettings;
	edits?: readonly PictureLookEdit[];
}

export interface PicturePreview {
	/** Shows `change` on `chosen` (the selected picture by default) once the pointer rests. */
	show(change: PictureLookChange, chosen?: ChosenPicture): void;
	/** Shows the picture as it is in the document again. */
	clear(): void;
	/** `clear`, and lets go of the small copy that looks were drawn on. */
	end(): void;
}

/** How long the pointer rests on an entry before it is drawn. */
const REST_MS = 80;
/** The part name of a drawn preview; no package has it. */
const PREVIEW_PART = 'dve-preview';

/** Paints the picture's own view, in the views that show it. */
function paintInView(
	{ view, pos }: ChosenPicture,
	preview: PreviewedPicture,
	undo: (() => void)[],
): void {
	const dom = view.nodeDOM(pos);
	const repaint = dom && pictureRepainters.get(dom);
	if (!repaint) return;
	undo.push(() => repaint());
	repaint(preview);
}

const canHover = () => Boolean(globalThis.matchMedia?.('(any-hover: hover)').matches);

export function createPicturePreview(host: PictureLookHost): PicturePreview {
	let timer: ReturnType<typeof setTimeout> | undefined;
	/** Counts requests: work for an older one is dropped. */
	let turn = 0;
	let running = false;
	let waiting: (() => Promise<void>) | undefined;
	let copy: { key: string; opened: Promise<PicturePreviewCopy> } | undefined;
	/** What takes the preview on screen away, each noted as it is painted. */
	const painted: (() => void)[] = [];
	let url: string | undefined;

	const restore = () => {
		window.removeEventListener('beforeprint', restore);
		for (let undo = painted.pop(); undo; undo = painted.pop()) undo();
		if (url) URL.revokeObjectURL(url);
		url = undefined;
	};
	const closeCopy = () => {
		void copy?.opened.then(({ bitmap }) => bitmap.close()).catch(() => undefined);
		copy = undefined;
	};
	/** The picture as the document has it now, when it may be edited. */
	const target = (chosen: ChosenPicture | undefined): ChosenPicture | undefined => {
		const view = host.view();
		if (!chosen || !view?.editable || chosen.view !== view) return undefined;
		const pos = locatePicture(chosen, chosen.state.doc, view.state.doc);
		if (pos === undefined || view.state.doc.nodeAt(pos) !== chosen.node) return undefined;
		const now = { ...chosen, state: view.state, pos };
		return editableTargets(view.state, [now]).length ? now : undefined;
	};
	const small = (bytes: Uint8Array, partName: string, widthPx: number) => {
		const key = `${partName} ${widthPx}`;
		if (copy?.key !== key) {
			closeCopy();
			copy = { key, opened: openPicturePreview(bytes, widthPx) };
		}
		return copy.opened;
	};

	const draw = async (change: PictureLookChange, chosen: ChosenPicture | undefined, at: number) => {
		const picture = target(chosen ?? chosenPicture(host));
		if (!picture) return restore();
		const { view, node } = picture;
		let { image } = picture;
		let drawn: string | undefined;
		try {
			const { settings } = change;
			const original = settings && untouchedImage(host, picture);
			if (settings && !original) return restore();
			if (original && hasPictureLook(settings)) {
				const opened = await small(original.bytes, original.partName, image.widthPx);
				if (at !== turn) return;
				const baked = await bakePicture(
					view.dom.ownerDocument,
					opened,
					settings,
					image.widthPx,
					opened.fullWidth,
				);
				if (at !== turn) return;
				drawn = URL.createObjectURL(baked.image);
				// Decoded first, so the picture does not blink.
				const probe = view.dom.ownerDocument.createElement('img');
				probe.src = drawn;
				await probe.decode();
				if (at !== turn) return;
				const next = { partName: PREVIEW_PART, contentType: baked.image.type };
				image = bakePictureLook(image, next, original, settings);
			} else if (original && image.pictureFill?.layer)
				image = bakePictureLook(image, original, original, {});
			image = (change.edits ?? []).reduce(formatPictureLook, image);
			// The document may have moved on while the look was drawn.
			const now = target(picture);
			if (!now) return restore();
			const source = drawn;
			const preview: PreviewedPicture = {
				node: node.type.create(pictureAttrs(node, image), null, node.marks),
				source: (part) => (part === PREVIEW_PART ? source : undefined),
			};
			// The last preview goes and this one comes in one step, so the picture does not blink.
			restore();
			// Print Layout hides the view of the body, but shows that of an open header or note.
			paintInView(now, preview, painted);
			paintOnPages(now, preview, host.printedPages?.(), painted);
			if (!painted.length) return;
			url = drawn;
			drawn = undefined;
			window.addEventListener('beforeprint', restore);
		} catch {
			// Choosing the entry says why it cannot be drawn.
			if (at === turn) restore();
		} finally {
			if (drawn) URL.revokeObjectURL(drawn);
		}
	};
	/** One drawing at a time; of those asked for meanwhile, only the last is drawn. */
	const run = async (job: () => Promise<void>) => {
		if (running) {
			waiting = job;
			return;
		}
		running = true;
		try {
			await job();
		} finally {
			running = false;
			const next = waiting;
			waiting = undefined;
			if (next) void run(next);
		}
	};
	const cancel = () => {
		turn += 1;
		clearTimeout(timer);
		waiting = undefined;
	};
	const clear = () => {
		cancel();
		restore();
	};
	return {
		show(change, chosen) {
			cancel();
			// A touch screen has no pointer to rest, and File > Options can turn previews off.
			if (host.livePreview?.() === false || !canHover()) return restore();
			const at = turn;
			timer = setTimeout(() => void run(() => draw(change, chosen, at)), REST_MS);
		},
		clear,
		end() {
			clear();
			closeCopy();
		},
	};
}
