import {
	officeObjectAfterEdit,
	officeObjectIcon,
	officeObjectPicture,
	type OfficeObjectKind,
	type OfficeObjectPicture,
} from 'ooxml-core/office-object';
import { rasterizeSvg } from '../picture-svg';

/** The picture a container keeps of an object, and the size it takes at 100%. */
export interface ObjectPreview {
	png: Uint8Array;
	widthPx: number;
	heightPx: number;
	/** The picture shows the object's content; an icon with its name otherwise. */
	showContent: boolean;
}

/** Drawn at twice its size, so it stays sharp on a dense screen, but no larger than this. */
const DENSITY = 2;
const MAX_SIDE_PX = 3000;

/** Cell text is measured with the fonts of this page. */
function canvasMeasure() {
	const context = document.createElement('canvas').getContext('2d');
	if (!context) return undefined;
	return (
		text: string,
		font: { family: string; sizePx: number; bold: boolean; italic: boolean },
	) => {
		const style = `${font.italic ? 'italic ' : ''}${font.bold ? 'bold ' : ''}`;
		context.font = `${style}${font.sizePx}px ${font.family}`;
		return context.measureText(text).width;
	};
}

async function contentPicture(
	bytes: Uint8Array,
	kind: OfficeObjectKind,
): Promise<OfficeObjectPicture | undefined> {
	if (kind !== 'vsdx') {
		const measureText = canvasMeasure();
		return officeObjectPicture(bytes, kind, measureText ? { measureText } : {});
	}
	return (await import('./drawing-picture')).drawingPicture(bytes);
}

async function rasterize(
	{ svg, widthPx, heightPx }: OfficeObjectPicture,
	showContent: boolean,
): Promise<ObjectPreview> {
	const side = Math.min(MAX_SIDE_PX, Math.max(widthPx, heightPx) * DENSITY);
	const { png } = await rasterizeSvg(new TextEncoder().encode(svg), side);
	return { png, widthPx, heightPx, showContent };
}

/**
 * The picture of an object: its content, or an icon with `caption`. Content that cannot be drawn
 * shows as the icon, so the object can still be inserted and opened.
 */
export async function objectPreview(
	bytes: Uint8Array,
	kind: OfficeObjectKind,
	caption: string,
	asIcon: boolean,
): Promise<ObjectPreview> {
	if (!asIcon)
		try {
			const picture = await contentPicture(bytes, kind);
			if (picture) return await rasterize(picture, true);
		} catch {
			// The icon below stands for it.
		}
	return rasterize(officeObjectIcon(kind, caption), false);
}

/** An object after an edit: the package to store, its new picture, and its change in size. */
export interface EditedObject {
	bytes: Uint8Array;
	preview: Uint8Array;
	/** The new size as factors of the old: the object keeps the scale it was given. */
	scaleX: number;
	scaleY: number;
}

/** Renews the picture of an object that was edited. An icon keeps its look and size. */
export async function editedObject(
	before: Uint8Array,
	saved: Uint8Array,
	kind: OfficeObjectKind,
	caption: string,
	asIcon: boolean,
): Promise<EditedObject> {
	// A workbook too large to be read here shows the cells it showed before; the edits are stored.
	const bytes = asIcon
		? saved
		: await officeObjectAfterEdit(before, saved, kind).catch(() => saved);
	const preview = await objectPreview(bytes, kind, caption, asIcon);
	const same = { bytes, preview: preview.png, scaleX: 1, scaleY: 1 };
	if (!preview.showContent) return same;
	const old = await contentPicture(before, kind).catch(() => undefined);
	return old
		? { ...same, scaleX: preview.widthPx / old.widthPx, scaleY: preview.heightPx / old.heightPx }
		: same;
}
