import { applyDrawingFrameProperties, type DrawingFrameProperties } from '../drawingml/write-frame';
import type { InlineImage } from './inline-model';
import type { XmlElement } from './xml';

/** Patch just the changed slots of a picture frame. An untouched crop, custom geometry,
 * effect list or camera keeps its original XML, including unknown extensions. */
export function writePictureFrame(props: XmlElement, image: InlineImage, base?: InlineImage): void {
	const frame: DrawingFrameProperties = {};
	const changed = (key: keyof InlineImage) =>
		JSON.stringify(image[key]) !== JSON.stringify(base?.[key]);
	if (!base || changed('geometry')) {
		frame.geometry = image.geometry?.preset ?? 'rect';
		if (image.geometry?.adjustments) frame.adjustments = image.geometry.adjustments;
	}
	if (changed('frameFill')) frame.fill = image.frameFill ?? null;
	if (changed('outline')) frame.line = image.outline ?? null;
	if (changed('effects')) frame.effects = image.effects ?? null;
	if (changed('picture3d')) {
		frame.scene3d = image.picture3d?.scene ?? null;
		frame.shape3d = image.picture3d?.shape ?? null;
	}
	applyDrawingFrameProperties(props, frame);
}
