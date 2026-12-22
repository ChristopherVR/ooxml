// Writes the untouched image behind a picture's look (`picture-layer.ts` reads it), or takes it off.
import { NS, buildXml, elements, parseXml, type XmlElement } from '../xml/index';
import { ARTISTIC_PRIMARY_ATTRIBUTE } from './picture-artistic';
import type { DrawingPictureEffect } from './picture-effects';
import {
	A14_NS,
	IMAGE_PROPS_EXTENSION,
	MAX_PICTURE_LAYER_MARKS,
	pictureExtensionList,
	pictureImageProps,
	type PictureLayerSettings,
} from './picture-layer';

/** Whether `settings` draw anything at all. */
export const hasPictureLook = (settings: PictureLayerSettings): boolean =>
	Boolean(
		settings.removal ||
		settings.sharpen ||
		settings.artistic ||
		(settings.temperature !== undefined && settings.temperature !== 6500) ||
		(settings.saturation !== undefined && settings.saturation !== 1),
	);

/** Removes the image properties of an extension list; true when the list is empty after it. */
function dropImageProps(list: XmlElement): boolean {
	for (let props = pictureImageProps(list); props; props = pictureImageProps(list))
		list.removeChild(props.parentNode as XmlElement);
	return elements(list).length === 0;
}

/** Writes `layer` (its image through the relationship `relId`) on a blip, or takes it off. */
export function writePictureLayer(
	blip: XmlElement,
	layer?: { relId: string; settings: PictureLayerSettings },
): void {
	let list = pictureExtensionList(blip);
	if (list && dropImageProps(list)) {
		if (!layer) blip.removeChild(list);
	}
	if (!layer) return;
	const doc = blip.ownerDocument;
	const node = (name: string, attributes: Record<string, number> = {}): XmlElement => {
		const out = doc.createElementNS(A14_NS, `a14:${name}`);
		for (const [key, value] of Object.entries(attributes)) {
			if (!Number.isFinite(value)) throw new RangeError('Picture settings must be finite');
			out.setAttribute(key, String(Math.round(value)));
		}
		return out;
	};
	if (!list) {
		list = doc.createElementNS(NS.a, 'a:extLst');
		blip.appendChild(list);
	}
	const image = node('imgLayer');
	image.setAttributeNS(NS.r, 'r:embed', layer.relId);
	const add = (child: XmlElement) => {
		const effect = node('imgEffect');
		effect.appendChild(child);
		image.appendChild(effect);
	};
	const { removal, sharpen, temperature, saturation, artistic } = layer.settings;
	if (removal) {
		const { top, bottom, left, right } = removal;
		const scaled = (values: Record<string, number>) =>
			Object.fromEntries(Object.entries(values).map(([key, value]) => [key, value * 100000]));
		const child = node('backgroundRemoval', scaled({ t: top, b: bottom, l: left, r: right }));
		for (const [name, marks] of [
			['foregroundMark', removal.foregroundMarks],
			['backgroundMark', removal.backgroundMarks],
		] as const)
			for (const { x1, y1, x2, y2 } of (marks ?? []).slice(0, MAX_PICTURE_LAYER_MARKS))
				child.appendChild(node(name, scaled({ x1, y1, x2, y2 })));
		add(child);
	}
	if (sharpen) add(node('sharpenSoften', { amount: sharpen * 100000 }));
	if (temperature !== undefined) add(node('colorTemperature', { colorTemp: temperature }));
	if (saturation !== undefined) add(node('saturation', { sat: saturation * 100000 }));
	if (artistic) {
		const primary = Object.hasOwn(ARTISTIC_PRIMARY_ATTRIBUTE, artistic.name)
			? ARTISTIC_PRIMARY_ATTRIBUTE[artistic.name]
			: undefined;
		if (!primary) throw new RangeError('Unknown artistic effect');
		add(
			node(
				artistic.name,
				artistic.radius === undefined
					? {}
					: { [primary]: artistic.radius * (primary === 'radius' ? 1 : 1000) },
			),
		);
	}
	const props = node('imgProps');
	props.appendChild(image);
	const extension = doc.createElementNS(NS.a, 'a:ext');
	extension.setAttribute('uri', IMAGE_PROPS_EXTENSION);
	extension.appendChild(props);
	list.appendChild(extension);
}

const holdsLayer = (
	effect: DrawingPictureEffect,
): effect is DrawingPictureEffect & { sourceXml: string } =>
	(effect.kind === 'artistic' || effect.kind === 'unsupported') &&
	Boolean(effect.sourceXml?.includes('imgProps'));

/** Whether the source markup of `effects` names an untouched image, readable here or not. */
export const keepsPictureLayer = (effects: readonly DrawingPictureEffect[]): boolean =>
	effects.some(holdsLayer);

/** `effects` without the layer their extension list names, for a picture that gets another image. */
export function withoutPictureLayer(
	effects: readonly DrawingPictureEffect[],
): DrawingPictureEffect[] {
	return effects.flatMap((effect) => {
		if (!holdsLayer(effect)) return [effect];
		const list = parseXml(effect.sourceXml).documentElement;
		if (list.localName !== 'extLst') return [effect];
		return dropImageProps(list)
			? []
			: [{ kind: 'unsupported' as const, name: 'extLst', sourceXml: buildXml(list) }];
	});
}
