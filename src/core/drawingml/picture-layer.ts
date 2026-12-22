// The original image a picture's look was made from (`a14:imgProps` in the blip's extension list).
// Office draws sharpening, saturation, tone, artistic effects and Remove Background into the image
// the picture shows, and keeps the untouched image here with the settings, so the look can be
// changed or taken off again. Nothing here is applied when a picture is drawn: the shown image
// already has it. The PowerPoint area reads the same extension from its own source tree
// (`pptx/core/core/runtime/image-a14-effects*.ts`).
import { NS, buildXml, elements, parseXml, type XmlElement } from '../xml/index';
import { ARTISTIC_PRIMARY_ATTRIBUTE } from './picture-artistic';
import type { DrawingPictureEffect } from './picture-effects';

export const A14_NS = 'http://schemas.microsoft.com/office/drawing/2010/main';
const IMAGE_PROPS_EXTENSION = '{BEBA8EAE-BF5A-486C-A8C5-ECC9F3942E4B}';

/** A stroke drawn over a picture, as fractions of it. */
export interface PictureMark {
	x1: number;
	y1: number;
	x2: number;
	y2: number;
}

/** Remove Background: the edges of what is kept, as fractions, and the strokes of the user. */
export interface PictureBackgroundRemoval {
	left: number;
	top: number;
	right: number;
	bottom: number;
	foregroundMarks?: PictureMark[] | undefined;
	backgroundMarks?: PictureMark[] | undefined;
}

/** What is drawn into the shown image; a setting that is absent changes nothing. */
export interface PictureLayerSettings {
	removal?: PictureBackgroundRemoval;
	/** -1 (softened) to 1 (sharpened). */
	sharpen?: number;
	/** Kelvin, 6500 neutral. */
	temperature?: number;
	/** 1 is unchanged, 0 grey, at most 4. */
	saturation?: number;
	/** The `a14:artistic*` element without its prefix, with its strength (0 to 100) when it names one. */
	artistic?: { name: string; radius?: number };
}

/** The untouched image, as a package part, and what was drawn into the one shown. */
export interface DrawingPictureLayer extends PictureLayerSettings {
	partName: string;
	contentType: string;
}

/** The strokes read from or written to a file, for each kind. */
export const MAX_PICTURE_LAYER_MARKS = 128;

const a14 = (parent: XmlElement | undefined, name: string): XmlElement[] =>
	parent
		? elements(parent).filter((node) => node.namespaceURI === A14_NS && node.localName === name)
		: [];
const extensionList = (blip: XmlElement): XmlElement | undefined =>
	elements(blip).find((node) => node.namespaceURI === NS.a && node.localName === 'extLst');
const imageProps = (list: XmlElement | undefined): XmlElement | undefined => {
	for (const extension of list ? elements(list) : []) {
		const props = a14(extension, 'imgProps')[0];
		if (props) return props;
	}
	return undefined;
};

const within = (value: number, low: number, high: number) =>
	Number.isFinite(value) && value >= low && value <= high;
const numbers = <K extends string>(node: XmlElement, names: readonly K[], scale: number) => {
	const out = {} as Record<K, number>;
	for (const name of names) {
		const raw = node.getAttribute(name);
		const value = raw ? Number(raw) / scale : NaN;
		if (!Number.isFinite(value)) return undefined;
		out[name] = value;
	}
	return out;
};

function readRemoval(node: XmlElement): PictureBackgroundRemoval | undefined {
	const box = numbers(node, ['l', 't', 'r', 'b'], 100000);
	if (!box) return undefined;
	const marks = (name: string) =>
		a14(node, name)
			.slice(0, MAX_PICTURE_LAYER_MARKS)
			.flatMap((mark) => numbers(mark, ['x1', 'y1', 'x2', 'y2'], 100000) ?? []);
	return {
		left: box.l,
		top: box.t,
		right: box.r,
		bottom: box.b,
		foregroundMarks: marks('foregroundMark'),
		backgroundMarks: marks('backgroundMark'),
	};
}

/** Adds the setting of one `a14:imgEffect` child to `settings`; false for one not understood. */
function readSetting(node: XmlElement, settings: PictureLayerSettings): boolean {
	const value = (name: string, scale: number, low: number, high: number) => {
		const read = numbers(node, [name], scale)?.[name];
		return read !== undefined && within(read, low, high) ? read : undefined;
	};
	if (node.localName === 'backgroundRemoval') {
		const removal = readRemoval(node);
		if (removal) settings.removal = removal;
		return Boolean(removal);
	}
	if (node.localName === 'sharpenSoften') {
		const amount = value('amount', 100000, -1, 1);
		if (amount !== undefined) settings.sharpen = amount;
		return amount !== undefined;
	}
	if (node.localName === 'colorTemperature') {
		const kelvin = value('colorTemp', 1, 1500, 11500);
		if (kelvin !== undefined) settings.temperature = kelvin;
		return kelvin !== undefined;
	}
	if (node.localName === 'saturation') {
		const amount = value('sat', 100000, 0, 4);
		if (amount !== undefined) settings.saturation = amount;
		return amount !== undefined;
	}
	const primary = Object.hasOwn(ARTISTIC_PRIMARY_ATTRIBUTE, node.localName)
		? ARTISTIC_PRIMARY_ATTRIBUTE[node.localName]
		: undefined;
	if (!primary) return false;
	const radius = value(primary, primary === 'radius' ? 1 : 1000, 0, 100);
	settings.artistic = { name: node.localName, ...(radius !== undefined && { radius }) };
	return true;
}

/**
 * The layer of a blip: the relationship of the untouched image and the settings. Undefined when it
 * has none, or when one of its effects is not modelled, since drawing the look again would lose it.
 */
export function readPictureLayer(
	blip: XmlElement | undefined,
): { relId: string; settings: PictureLayerSettings } | undefined {
	const props = blip && imageProps(extensionList(blip));
	const layers = a14(props, 'imgLayer');
	const relId = layers[0]?.getAttributeNS(NS.r, 'embed');
	if (!relId || layers.length !== 1) return undefined;
	const settings: PictureLayerSettings = {};
	for (const effect of a14(layers[0], 'imgEffect'))
		for (const node of elements(effect)) if (!readSetting(node, settings)) return undefined;
	return { relId, settings };
}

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
	for (let props = imageProps(list); props; props = imageProps(list))
		list.removeChild(props.parentNode as XmlElement);
	return elements(list).length === 0;
}

/** Writes `layer` (its image through the relationship `relId`) on a blip, or takes it off. */
export function writePictureLayer(
	blip: XmlElement,
	layer?: { relId: string; settings: PictureLayerSettings },
): void {
	let list = extensionList(blip);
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
