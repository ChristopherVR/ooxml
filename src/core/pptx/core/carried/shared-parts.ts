/**
 * What an element of a shared deck needs from the file it was read from, and what of that the person
 * at this page has.
 *
 * @module core/carried/shared-parts
 */
import { resolvePartPath, type Relationship } from '../../../opc/relationships';
import {
	elementRelationshipIds,
	isRelationshipAttribute,
} from '../core/runtime/element-relationship-ids';
import { olePartPath } from '../core/runtime/save-shape-xml-ole';
import { isInternalSlideTarget } from '../core/builders/PptxSlideRelationshipRegistry';
import { stripXmlOrderSuffix } from '../geometry/custom-geometry-command-order';
import type { PptxElement } from '../types';
import { CARRIED_FIELDS, isCarriedPath, isMarkupField, type CarriedField } from './format';
import type { ManifestPart, PartManifest } from './part-manifest';
import { extensionOf, isEmbeddedFile, relationshipKind } from './part-kinds';

type Fields = Record<string, unknown>;

const isFields = (value: unknown): value is Fields =>
	typeof value === 'object' && value !== null && !ArrayBuffer.isView(value);

/** Pictures a page draws as they are. Of any other kind it shows a version made from the part. */
const SHOWN_AS_IS = /^(?:png|jpe?g|jfif|jpe|gif|bmp|dib|webp|avif|ico)$/u;
/** Kinds of relationship whose part no field of the model names. */
const UNNAMED = /^(?:diagram[A-Z]|customXml|tags|hdphoto|slide$|slideLayout$)/u;

/** The ids an element names in its links, with the address the model has for each. */
export interface ElementLinks {
	readonly targets: ReadonlyMap<string, string>;
	/** Links to a slide of the deck. */
	readonly slides: ReadonlySet<string>;
}

/** Visit every object of the element's own fields; a group's children are elements of their own. */
function visitOwn(element: PptxElement, visit: (node: Fields, name: string) => void): void {
	const seen = new WeakSet<object>();
	const walk = (value: unknown, name: string): void => {
		if (!isFields(value) || seen.has(value)) return;
		seen.add(value);
		if (Array.isArray(value)) {
			for (const item of value as unknown[]) walk(item, name);
			return;
		}
		visit(value, name);
		for (const [key, child] of Object.entries(value))
			if (isFields(child) && !(value === (element as unknown) && key === 'children'))
				walk(child, stripXmlOrderSuffix(key.slice(key.indexOf(':') + 1)));
	};
	walk(element, '');
}

export function elementLinks(element: PptxElement): ElementLinks {
	const targets = new Map<string, string>();
	const slides = new Set<string>();
	const note = (id: unknown, target: unknown): void => {
		if (typeof id !== 'string' || id === '') return;
		if (typeof target !== 'string' || target === '') {
			if (!targets.has(id)) targets.set(id, '');
		} else if (isInternalSlideTarget(target)) slides.add(id);
		else targets.set(id, target);
	};
	visitOwn(element, (node, name) => {
		if (name === 'actionClick' || name === 'actionHover') note(node.rId, node.url);
		if (/^hlink(?:Click|Hover|MouseOver)$/u.test(name)) {
			const id = node['@_r:id'];
			if (/^ppaction:\/\/hlinksldjump/iu.test(String(node['@_action'])) && typeof id === 'string')
				slides.add(id);
			else note(id, undefined);
		}
		if ('hyperlinkRId' in node) note(node.hyperlinkRId, node.hyperlink);
	});
	slides.delete('');
	for (const id of slides) targets.delete(id);
	return { targets, slides };
}

/** Take the ids for which `isGone` holds out of the element; the model says where they lead. */
export function forgetLinkIds(element: PptxElement, isGone: (id: string) => boolean): void {
	visitOwn(element, (node, name) => {
		for (const [key, value] of Object.entries(node)) {
			const isId =
				isRelationshipAttribute(key) || (key === 'rId' && /^action(?:Click|Hover)$/u.test(name));
			if (!isId || typeof value !== 'string' || !isGone(value)) continue;
			if (key.startsWith('@_')) node[key] = '';
			else delete node[key];
		}
	});
}

/** The field of the element, or of something in it, that shows `part`: its URL, and where it is. */
export function shownPart(
	element: PptxElement,
	part: string,
): { url: string; field?: CarriedField | undefined } | undefined {
	const fields = element as unknown as Fields;
	const source = element.relationshipSourcePath ?? '';
	for (const field of CARRIED_FIELDS) {
		const url = fields[field];
		if (typeof url !== 'string') continue;
		const name =
			field === 'oleEmbeddedData'
				? element.type === 'ole' && element.oleTarget && !element.isLinked
					? olePartPath(source, element.oleTarget)
					: undefined
				: fields[field.replace(/Data$/u, 'Path')];
		if (name === part || (field === 'mediaData' && fields.embeddedMediaPath === part))
			return { url, field };
	}
	let url: string | undefined;
	visitOwn(element, (node) => {
		for (const [key, value] of Object.entries(node)) {
			if (value !== part || isMarkupField(key) || !key.endsWith('Path')) continue;
			for (const suffix of ['Url', 'Data', '']) {
				const beside = node[key.replace(/Path$/u, suffix)];
				// `previewImage` can be the path as the relationship has it.
				if (typeof beside === 'string' && /^[a-z][\w+.-]*:/iu.test(beside)) url ??= beside;
			}
		}
	});
	return url === undefined ? undefined : { url };
}

/** Whether what `element` shows of a part is the part itself, so that nobody needs to send it. */
export const isShownWhole = (part: string, type: string, element: PptxElement): boolean =>
	// A save writes the container again for a file that was edited or replaced.
	(element.type === 'ole' && element.oleContentDirty === true && isEmbeddedFile(type)) ||
	/^(?:media|video|audio|model3d)$/u.test(relationshipKind(type)) ||
	(relationshipKind(type) === 'image' && SHOWN_AS_IS.test(extensionOf(part))) ||
	// The bytes in an OLE container are not those of the file in it.
	(relationshipKind(type) === 'package' && extensionOf(part) !== 'bin');

/** The relationships of the source of an element, and its description, in the file of this page. */
export interface OwnSource {
	readonly manifest: PartManifest;
	readonly relationships: ReadonlyMap<string, Relationship>;
}

/** An id of an element that leads to nothing, or to something else, in the file of this page. */
export interface ForeignPart {
	readonly id: string;
	/** `undefined` when nobody said what it is. */
	readonly part?: ManifestPart | undefined;
	/** The file of this page has a part in its place: another version of it, as far as one can tell. */
	readonly hasOwn: boolean;
	/** It is a link, which needs no part. */
	readonly isLink?: true | undefined;
}

/** The values by which the model names parts. */
function namedParts(element: PptxElement, source: string): Set<string> {
	const names = new Set<string>();
	visitOwn(element, (node) => {
		for (const [key, value] of Object.entries(node))
			if (typeof value === 'string' && value.length < 1024 && !isMarkupField(key)) names.add(value);
	});
	if (element.type === 'ole' && element.oleTarget)
		names.add(olePartPath(source, element.oleTarget));
	return names;
}

/**
 * The parts of `element` that the file of this page does not have. `room` describes its source as the
 * room has it, `own` as this file has it. Without a description from the room (an earlier release
 * shared the slide) an id counts as this file's when it leads to a part the model names.
 */
export function foreignParts(
	element: PptxElement,
	room: PartManifest | undefined,
	own: OwnSource | undefined,
	links: ElementLinks,
): ForeignPart[] {
	const source = element.relationshipSourcePath;
	if (!source || element.carriedParts !== undefined || isCarriedPath(source)) return [];
	const foreign: ForeignPart[] = [];
	let names: Set<string> | undefined;
	for (const id of elementRelationshipIds(element)) {
		const mine = own?.relationships.get(id);
		const part = room?.parts.get(id);
		const link = room?.links.get(id)?.target ?? links.targets.get(id);
		const isJump = room?.slides.has(id) || links.slides.has(id);
		if (!part && (isJump || link !== undefined)) {
			const isOwn = isJump
				? !!mine && relationshipKind(mine.type) === 'slide'
				: mine?.mode === 'External' && (link === '' || link === mine.target);
			if (!isOwn) foreign.push({ id, hasOwn: false, isLink: true });
			continue;
		}
		const target = mine && mine.mode !== 'External' ? resolvePartPath(source, mine.target) : '';
		const isNamed = (): boolean =>
			!!mine &&
			(mine.mode === 'External' ||
				UNNAMED.test(relationshipKind(mine.type)) ||
				(names ??= namedParts(element, source)).has(target));
		if (part) {
			const same = own?.manifest.parts.get(id);
			// The model names the parts as they are called in the file it was read from.
			if (same?.digest === part.digest && String(same.names) === String(part.names)) continue;
			const sameKind = !!mine && relationshipKind(mine.type) === relationshipKind(part.type);
			foreign.push({ id, part, hasOwn: sameKind && isNamed() });
		} else if (room ? !mine : !isNamed()) foreign.push({ id, hasOwn: false });
	}
	return foreign;
}

/**
 * Whether `element` is a picture of which there is only the name of its part, and this file has a
 * part of that name. A room that is backed by the file shares its pictures like that.
 */
export function isNamedPicture(
	element: PptxElement,
	room: PartManifest | undefined,
	has: (part: string) => boolean,
): boolean {
	if (room || (element.type !== 'picture' && element.type !== 'image')) return false;
	return !element.imageData && !!element.imagePath && has(element.imagePath);
}

/** What a save would have to do without, or with less of. */
export interface UnmetPart {
	/** By which it can be asked for; `undefined` when nobody said what it is. */
	readonly digest?: string | undefined;
	/**
	 * This file has another version in its place, which a save keeps, and the model has what is new in
	 * it. Not so for an embedded file, of which the model has nothing.
	 */
	readonly hasOwn: boolean;
	/** A picture, sound, video or model as the element shows it, which the room has as media. */
	readonly isMedia?: boolean | undefined;
}

/** Fields that let an element without a description be made again as it was. */
const WHOLE_FIELD: Readonly<Record<string, string>> = {
	picture: 'imageData',
	image: 'imageData',
	media: 'mediaData',
	ole: 'oleEmbeddedData',
};

/** The foreign parts of `element` that it does not show in full itself. */
export function unmetParts(
	element: PptxElement,
	room: PartManifest | undefined,
	own: OwnSource | undefined,
	has: (part: string) => boolean,
): UnmetPart[] {
	if (!element.relationshipSourcePath || isNamedPicture(element, room, has)) return [];
	return foreignParts(element, room, own, elementLinks(element)).flatMap(
		({ part, hasOwn, isLink }) => {
			if (isLink) return [];
			if (part) {
				const name = part.names[0]!;
				const isShown = isShownWhole(name, part.type, element) && shownPart(element, name);
				return isShown
					? []
					: {
							digest: part.digest,
							hasOwn: hasOwn && !isEmbeddedFile(part.type),
							isMedia: !isEmbeddedFile(part.type) && isShownWhole(name, part.type, element),
						};
			}
			const field = WHOLE_FIELD[element.type];
			return field && (element as unknown as Fields)[field] ? [] : { hasOwn };
		},
	);
}
