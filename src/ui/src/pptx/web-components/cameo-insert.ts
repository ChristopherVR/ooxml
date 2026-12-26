import type { ImagePptxElement } from 'ooxml-core/pptx';
import { renderLocalSvg } from '../../form/local-svg';
import { generateElementId } from '../render/element-clipboard';
import type { CanvasSize } from '../types';

const POSTER =
	'<svg xmlns="http://www.w3.org/2000/svg" width="192" height="192" viewBox="0 0 192 192"><rect x="-2000" y="-2000" width="4192" height="4192" fill="#28394c"/><circle cx="96" cy="72" r="28" fill="#9eafc3"/><path d="M40 166v-10a56 56 0 0 1 112 0v10Z" fill="#9eafc3"/></svg>';

export async function createCameoElement(
	doc: Document,
	{ width, height }: CanvasSize,
	name: string,
	/** The frame it will fill, so that its picture is not stretched. */
	frame: CanvasSize = { width: 1, height: 1 },
): Promise<ImagePptxElement> {
	const size = Math.min(width, height) * 0.3;
	const scale = 192 / Math.min(frame.width, frame.height);
	const side = (length: number) => Math.min(1920, Math.round(length * scale));
	const [across, down] = [side(frame.width), side(frame.height)];
	const poster = await renderLocalSvg(
		doc,
		POSTER.replace('width="192" height="192"', `width="${across}" height="${down}"`),
		across,
		down,
	);
	return {
		type: 'image',
		id: generateElementId(),
		name,
		altText: name,
		x: width - size - width * 0.05,
		y: height - size - height * 0.05,
		width: size,
		height: size,
		shapeType: 'ellipse',
		cropShape: 'ellipse',
		imageData: poster.toDataURL('image/png'),
		liveFeed: true,
	};
}
