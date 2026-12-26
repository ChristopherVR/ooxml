/**
 * Take references an element can no longer resolve out of it: relationship ids without a part, and
 * places in the file it came from (a slide to jump to, a custom show). What stays is an element
 * that says less, never one that says something else: an id left in place would name another part
 * of the file it is pasted into.
 *
 * @module core/carried/detach
 */
import type { PptxElement, XmlObject } from '../types';
import {
	GROUP_CHILD_KEYS,
	isRelationshipAttribute,
	OWN_MARKUP_KEYS,
} from '../core/runtime/element-relationship-ids';
import { isInternalSlideTarget } from '../core/builders/PptxSlideRelationshipRegistry';
import { stripXmlOrderSuffix } from '../geometry/custom-geometry-command-order';
import { plainElement } from './plain-element';

/** Why something of a pasted element was left out; the notice names each reason once. */
export const LEFT_OUT_REASONS = [
	/** A link to a slide or a custom show of the other file. */
	'slideLink',
	/** A zoom became a picture of its preview. */
	'zoom',
	/** A part was missing or of a kind that is not taken along, or an address was no address. */
	'part',
	/** A part was larger than an element, or the shared session, can take. */
	'size',
	/** The element was made again from what is shown, without its original part. */
	'rebuilt',
	/** Nothing of the element could be shown without its part. */
	'element',
	/** The styles of one of the two files could not be read, so a table looks different. */
	'tableStyle',
] as const;
export type LeftOutReason = (typeof LEFT_OUT_REASONS)[number];

type Fields = Record<string, unknown>;

/** Nodes without which the shape shows nothing: dropping one means the shape itself is lost. */
const MAIN_NODES: ReadonlySet<string> = new Set([
	'chart',
	'relIds',
	'oleObj',
	'contentPart',
	'model3d',
	'videoFile',
	'audioFile',
	'wavAudioFile',
	'quickTimeFile',
	'control',
	'media',
]);
/** Element types whose own `a:blip` is their content rather than a fill. */
const PICTURE_TYPES: ReadonlySet<string> = new Set(['picture', 'image', 'media', 'ole', 'model3d']);
/** Nodes that mean nothing without the picture they lost. */
const PICTURE_NODES: ReadonlySet<string> = new Set(['blipFill', 'buBlip', 'imageBlipFillXml']);
/** Nodes that go with the last thing in them. */
const WRAPPERS: ReadonlySet<string> = new Set(['ext', 'imgProps']);

/** Jumps to a place that only the file of the element has. */
const DECK_JUMP = /^ppaction:\/\/(?:hlinksldjump|customshow)/iu;

const localName = (key: string): string => stripXmlOrderSuffix(key.slice(key.indexOf(':') + 1));
const isObject = (value: unknown): value is Fields =>
	typeof value === 'object' && value !== null && !ArrayBuffer.isView(value);

class Detacher {
	readonly reasons = new Set<LeftOutReason>();
	/** The element lost the part it shows. */
	lostMain = false;
	/** Runs, bullets and paragraph defaults can share one node: each node gets one answer. */
	readonly #answers = new WeakMap<object, boolean>();

	constructor(
		private readonly element: PptxElement,
		private readonly lost: ReadonlyMap<string, LeftOutReason>,
		private readonly dropJumps: boolean,
	) {}

	/** Whether `node`, found as `name`, has to go. */
	visit(node: Fields, name: string, skip?: ReadonlySet<string>): boolean {
		const known = this.#answers.get(node);
		if (known !== undefined) return known;
		this.#answers.set(node, false);
		const goes = this.#holderGoes(node, name) || this.#emptied(node, name, skip);
		this.#answers.set(node, goes);
		return goes;
	}

	/** Go through the children of `node`; true when `node` means nothing without what went. */
	#emptied(node: Fields, name: string, skip?: ReadonlySet<string>): boolean {
		let dropped = false;
		for (const [key, value] of Object.entries(node)) {
			if (!isObject(value) || skip?.has(key)) continue;
			const local = localName(key);
			if (Array.isArray(value)) {
				const items = value as unknown[];
				const kept = items.filter((item) => !(isObject(item) && this.visit(item, local)));
				if (kept.length === items.length) continue;
				dropped = true;
				if (kept.length > 0) node[key] = kept;
				else delete node[key];
			} else if (this.visit(value, local)) {
				dropped = true;
				delete node[key];
			}
		}
		if (!dropped) return false;
		return PICTURE_NODES.has(name) || (WRAPPERS.has(name) && !Object.values(node).some(isContent));
	}

	#holderGoes(node: Fields, name: string): boolean {
		if (this.dropJumps && jumps(node)) {
			this.reasons.add('slideLink');
			if (!isStyle(node)) return true;
			if (isInternalLink(node.hyperlinkMouseOver)) clear(node, 'hyperlinkMouseOver');
			if (jumps({ ...node, hyperlinkMouseOver: undefined })) clearHyperlink(node);
		}
		let others = false;
		let markup = false;
		for (const [key, value] of Object.entries(node)) {
			// `rId` is an id only in an action; other records use the name for text of their own.
			const isId =
				isRelationshipAttribute(key) ||
				(key === 'rId' && (name === 'actionClick' || name === 'actionHover'));
			if (!isId || typeof value !== 'string') continue;
			const reason = this.lost.get(value);
			if (reason === undefined) {
				others ||= value !== '' && key.startsWith('@_');
				continue;
			}
			this.reasons.add(reason);
			delete node[key];
			markup ||= key.startsWith('@_');
			if (key === 'hyperlinkRId') clearHyperlink(node);
			else if (key === 'soundRId') delete node.soundPath;
			else if (key === 'rId') return true;
		}
		if (!markup) return false;
		if (name === 'blip' && PICTURE_TYPES.has(this.element.type)) {
			// Its crop and effects stay for the picture that is made again.
			this.lostMain ||= !others;
			return false;
		}
		this.lostMain ||= MAIN_NODES.has(name);
		return !others;
	}
}

const isStyle = (node: Fields): boolean =>
	Object.keys(node).some((key) => key.startsWith('hyperlink'));

const isInternalLink = (target: unknown): boolean =>
	typeof target === 'string' && isInternalSlideTarget(target);

/** Whether a link, in markup or in the model, leads to a place in the file of the element. */
function jumps(node: Fields): boolean {
	const action = node['@_action'] ?? node.action ?? node.hyperlinkAction;
	return (
		(typeof action === 'string' && DECK_JUMP.test(action)) ||
		typeof node.targetSlideIndex === 'number' ||
		typeof node.hyperlinkTargetSlideIndex === 'number' ||
		isInternalLink(node.hyperlink) ||
		isInternalLink(node.hyperlinkMouseOver)
	);
}

const isContent = (value: unknown): boolean =>
	isObject(value) && (!Array.isArray(value) || value.length > 0);

function clear(style: Fields, prefix: string, except?: string): void {
	for (const key of Object.keys(style))
		if (key.startsWith(prefix) && !(except && key.startsWith(except))) delete style[key];
}

const clearHyperlink = (style: Fields): void => clear(style, 'hyperlink', 'hyperlinkMouseOver');

export interface DetachResult {
	readonly element: PptxElement | undefined;
	readonly reasons: ReadonlySet<LeftOutReason>;
}

/**
 * `element` (a private copy) without the ids in `lost`, and with `dropJumps` without its links to
 * places of its own file. An element that loses the part it shows is made again from the model;
 * `undefined` when the model does not have it either. A group's children are left to the caller.
 */
export function detach(
	element: PptxElement,
	lost: ReadonlyMap<string, LeftOutReason>,
	dropJumps: boolean,
): DetachResult {
	const detacher = new Detacher(element, lost, dropJumps);
	const fields = element as unknown as Fields;
	for (const key of OWN_MARKUP_KEYS) {
		const value = fields[key];
		if (!isObject(value)) continue;
		// The original can share its markup with an undo snapshot, or with a layout.
		const copy = structuredClone(value);
		fields[key] = copy;
		const skip = key === 'rawXml' && element.type === 'group' ? GROUP_CHILD_KEYS : undefined;
		const name = key.startsWith('action') ? key : '';
		if (Array.isArray(copy)) {
			fields[key] = (copy as unknown[]).filter(
				(item) => !(isObject(item) && detacher.visit(item, name)),
			);
		} else if (detacher.visit(copy, key === 'rawXml' ? rootName(copy) : name, skip)) {
			delete fields[key];
		}
	}
	for (const [holder, key] of typedIds(element)) {
		const reason = typeof holder[key] === 'string' && lost.get(holder[key]);
		if (!reason) continue;
		detacher.reasons.add(reason);
		detacher.lostMain = true;
	}
	const { reasons } = detacher;
	if (!detacher.lostMain && (element.type !== 'zoom' || !dropJumps)) return { element, reasons };
	const plain = plainElement(element);
	// It still holds its file, of whatever kind that is: only the markup around it is new.
	if (plain?.type === 'ole') reasons.delete('part');
	reasons.add(!plain ? 'element' : element.type === 'zoom' ? 'zoom' : 'rebuilt');
	return { element: plain, reasons };
}

/**
 * Let go of every shape a connector in `elements` is glued to that is not in `elements` as well: its
 * id is that of another shape in the file the connector is pasted into.
 */
export function detachConnectors(elements: readonly PptxElement[]): void {
	const all: PptxElement[] = [];
	const collect = (element: PptxElement): void => {
		all.push(element);
		if (element.type === 'group') element.children.forEach(collect);
	};
	elements.forEach(collect);
	const ids = new Set(
		all.flatMap(({ id, shapeId }) => (shapeId === undefined ? [id] : [id, shapeId])),
	);
	for (const element of all) {
		if (element.type !== 'connector' || !element.shapeStyle) continue;
		const style = { ...element.shapeStyle };
		for (const key of ['connectorStartConnection', 'connectorEndConnection'] as const)
			if (style[key]?.shapeId && !ids.has(style[key].shapeId)) style[key] = null;
		element.shapeStyle = style;
	}
}

/** `p:contentPart` holds its id itself, so its name is that of the shape. */
const rootName = (shape: XmlObject | Fields): string => ('@_r:id' in shape ? 'contentPart' : '');

function typedIds(element: PptxElement): [Fields, string][] {
	if (element.type === 'chart' && element.chartData)
		return [[element.chartData as unknown as Fields, 'chartRelationshipId']];
	if (element.type === 'smartArt' && element.smartArtData) {
		const data = element.smartArtData as unknown as Fields;
		return ['dataRelId', 'layoutRelId', 'styleRelId', 'colorsRelId', 'drawingRelId'].map((key) => [
			data,
			key,
		]);
	}
	return [];
}
