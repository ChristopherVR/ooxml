/**
 * Linked web content in a viewer's own view of the deck.
 *
 * A deck can link a picture, fill, background, bullet, table texture, poster,
 * sound, audio, video or model to a web address instead of embedding it. The
 * document model keeps that address as the deck's content: it is saved,
 * collaborated and undone like any other field. Whether the browser may fetch
 * it is a choice each viewer makes for itself (`external-content-policy`), so
 * the gate sits where the model becomes markup: every surface that draws the
 * deck reads it through {@link linkedContentView}, which withholds the
 * addresses until that viewer allows them, and every sound it plays goes
 * through `deck-sound`. Enabling the content redraws; nothing reloads and
 * nothing in the model changes.
 *
 * @module render/options/linked-content
 */
import { isWebResourceUrl } from 'ooxml-core/opc';
import { isPictureMap, RESOURCE_FIELD } from 'ooxml-core/pptx';

/**
 * Resource-named fields that hold an address the deck only opens when it is
 * clicked (a hyperlink action, a link that failed validation, a linked
 * workbook), so drawing never fetches them.
 */
const CLICKED_ADDRESS_FIELDS: ReadonlySet<string> = new Set([
	'url',
	'hyperlinkInvalidUrl',
	'targetPath',
]);

/** Whether `value` is a web address a browser would fetch (`http:` or `https:`). */
export function isWebAddress(value: unknown): value is string {
	return typeof value === 'string' && /^https?:\/\//iu.test(value);
}

/**
 * Whether a web address under `key` is fetched when the deck is drawn. The address itself is
 * classified as a browser reads it (`isWebResourceUrl`), for consent only: that never admits one
 * for drawing or playback, which `resource-src` and `cssPictureUrl` decide. XML the
 * model keeps verbatim (`@_` attributes) holds namespace and schema
 * identifiers, never something a surface fetches.
 */
function isFetchedField(key: string): boolean {
	return !key.startsWith('@_') && RESOURCE_FIELD.test(key) && !CLICKED_ADDRESS_FIELDS.has(key);
}

/** Whether `value`, held under `key`, is withheld. In a map of pictures each value is fetched. */
function isWithheld(key: string, value: string, inMap: boolean): boolean {
	return (inMap || isFetchedField(key)) && isWebResourceUrl(value);
}

function isTraversable(value: unknown): value is Record<string, unknown> | unknown[] {
	if (Array.isArray(value)) {
		return true;
	}
	if (typeof value !== 'object' || value === null) {
		return false;
	}
	const proto = Object.getPrototypeOf(value) as unknown;
	return proto === Object.prototype || proto === null;
}

/**
 * On the view of a picture whose every source was withheld (`render/blocked-picture`). A symbol, so
 * a surface that spreads the view keeps it while no serialization or comparison of fields sees it.
 */
export const WITHHELD_PICTURE: unique symbol = Symbol('withheld-picture');

function markWithheldPicture(view: Record<string | symbol, unknown>): void {
	if (view['type'] !== 'picture' && view['type'] !== 'image') return;
	if (view['imageData'] || view['imagePath'] || view['svgData'] || view['svgPath']) return;
	view[WITHHELD_PICTURE] = true;
}

// Model objects are replaced, never mutated, so a result per object stays valid. A map of pictures
// (`isPictureMap`) is read by another rule than an object with fields, so it has its own.
const withheldByValue = new WeakMap<object, unknown>();
const withheldByMap = new WeakMap<object, unknown>();
const linksByValue = new WeakMap<object, boolean>();
const linksByMap = new WeakMap<object, boolean>();
// Each withheld copy back to the model object it was made from (`restoreLinkedContent`).
const modelByView = new WeakMap<object, object>();

/**
 * Verbatim XML passthrough and the rules of a SmartArt layout. The layout definition supplies
 * geometry and placement, with picture sources held separately by the diagram and its drawing.
 */
const SKIP_SUBTREE_FIELDS: ReadonlySet<string> = new Set([
	'rawXml',
	'rawTiming',
	'inkPartRawXml',
	'rawMediaReferenceXml',
	'extLstXml',
	'paragraphDefaultRunPropertiesXml',
	'paragraphPropertiesExtLstXml',
	'layoutDefinition',
	'backgroundFillXml',
]);

/** Whether the walk leaves out `key` of `value`: inherited, or a subtree no surface fetches from. */
function isSkipped(value: object, key: string, inMap: boolean): boolean {
	return (
		!Object.prototype.hasOwnProperty.call(value, key) || (!inMap && SKIP_SUBTREE_FIELDS.has(key))
	);
}

function withhold(value: unknown, seen: Set<object>, inMap = false): unknown {
	if (!isTraversable(value) || seen.has(value)) {
		return value;
	}
	const memos = inMap ? withheldByMap : withheldByValue;
	const memo = memos.get(value);
	if (memo !== undefined) {
		return memo;
	}
	seen.add(value);
	let result: unknown = value;
	if (Array.isArray(value)) {
		let copy: unknown[] | undefined;
		for (let index = 0; index < value.length; index++) {
			const item = value[index];
			const next = inMap && isWebResourceUrl(item) ? undefined : withhold(item, seen);
			if (next !== item) {
				copy ??= [...value];
				copy[index] = next;
			}
		}
		result = copy ?? value;
	} else {
		let copy: Record<string, unknown> | undefined;
		let removed = false;
		for (const key in value) {
			if (isSkipped(value, key, inMap)) {
				continue;
			}
			const item = value[key];
			if (typeof item === 'string') {
				if (isWithheld(key, item, inMap)) {
					copy ??= { ...value };
					delete copy[key];
					removed = true;
				}
				continue;
			}
			if (item !== null && typeof item === 'object') {
				const next = withhold(item, seen, isPictureMap(key));
				if (next !== item) {
					copy ??= { ...value };
					copy[key] = next;
				}
			}
		}
		if (copy && removed) markWithheldPicture(copy);
		result = copy ?? value;
	}
	seen.delete(value);
	memos.set(value, result);
	if (result !== value) {
		modelByView.set(result as object, value);
	}
	return result;
}

function restore(value: unknown, seen: Set<object>): unknown {
	if (!isTraversable(value) || seen.has(value)) {
		return value;
	}
	const model = modelByView.get(value);
	if (model) {
		return model;
	}
	seen.add(value);
	let result: unknown = value;
	if (Array.isArray(value)) {
		let copy: unknown[] | undefined;
		for (let index = 0; index < value.length; index++) {
			const item = value[index];
			const next = restore(item, seen);
			if (next !== item) {
				copy ??= [...value];
				copy[index] = next;
			}
		}
		result = copy ?? value;
	} else {
		let copy: Record<string, unknown> | undefined;
		for (const key in value) {
			if (isSkipped(value, key, false)) {
				continue;
			}
			const item = value[key];
			if (item !== null && typeof item === 'object') {
				const next = restore(item, seen);
				if (next !== item) {
					copy ??= { ...value };
					copy[key] = next;
				}
			}
		}
		result = copy ?? value;
	}
	seen.delete(value);
	return result;
}

function links(value: unknown, seen: Set<object>, inMap = false): boolean {
	if (!isTraversable(value) || seen.has(value)) {
		return false;
	}
	const memos = inMap ? linksByMap : linksByValue;
	const memo = memos.get(value);
	if (memo !== undefined) {
		return memo;
	}
	seen.add(value);
	let found = false;
	if (Array.isArray(value)) {
		for (let index = 0; index < value.length; index++) {
			if ((inMap && isWebResourceUrl(value[index])) || links(value[index], seen)) {
				found = true;
				break;
			}
		}
	} else {
		for (const key in value) {
			if (isSkipped(value, key, inMap)) {
				continue;
			}
			const item = value[key];
			if (typeof item === 'string') {
				if (isWithheld(key, item, inMap)) {
					found = true;
					break;
				}
			} else if (
				item !== null &&
				typeof item === 'object' &&
				links(item, seen, isPictureMap(key))
			) {
				found = true;
				break;
			}
		}
	}
	seen.delete(value);
	memos.set(value, found);
	return found;
}

/**
 * `value` (a slide, an element, a list of them, a table style map, ...) with
 * every linked web address a surface would fetch removed. Objects without one
 * are returned as they are, so a surface keeps its identity checks and memos;
 * the rest are shallow copies. Pure: the model itself is never changed.
 */
export function withholdLinkedContent<T>(value: T): T {
	return withhold(value, new Set()) as T;
}

/**
 * An edit a surface built from what it drew, turned back into model data: every part the edit
 * kept from a {@link withholdLinkedContent} copy is replaced by the model object that copy was
 * made from, links included. Parts the edit rebuilt keep what the edit made. For a surface that
 * commits a whole structure (SmartArt data, chart data) derived from the element it drew.
 */
export function restoreLinkedContent<T>(value: T): T {
	return restore(value, new Set()) as T;
}

/** Whether `value` holds a linked web address that {@link withholdLinkedContent} would remove. */
export function hasLinkedContent(value: unknown): boolean {
	return links(value, new Set());
}

/**
 * What a surface draws: `value` itself once this viewer allows linked content
 * (`resolveExternalContentView`), otherwise {@link withholdLinkedContent}.
 */
export function linkedContentView<T>(value: T, allowed: boolean): T {
	return allowed ? value : withholdLinkedContent(value);
}

/**
 * One address as a surface may hand it to the browser: `undefined` for a web address this
 * viewer has not allowed. For a preview that draws a single field (an inspector thumbnail)
 * rather than a whole slide or element.
 */
export function linkedContentUrl(url: string | undefined, allowed: boolean): string | undefined {
	return allowed || !isWebResourceUrl(url) ? url : undefined;
}
