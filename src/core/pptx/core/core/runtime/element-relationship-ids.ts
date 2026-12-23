/**
 * The relationship ids a slide element names, read and renamed in one place.
 *
 * An element names the parts it shows through ids that only mean something on the part that
 * declares them: `r:id` / `r:embed` / `r:link` / `r:dm` ... attributes in its markup, plus the
 * copies of those ids the typed model keeps (a chart's `chartRelationshipId`, a diagram's
 * `dataRelId` and siblings, the last also naming the drawing relationship that only the data
 * part cites). Markup of other parts (a chart's own XML, an ink part) is not read: its ids belong
 * to that part.
 *
 * @module core/core/runtime/element-relationship-ids
 */
import type { PptxElement, XmlObject } from '../../types';
import { isTemplateElementId } from '../../utils/group-ops';
import { alternateContentBlocks, packageSaveCopy } from './package-save-copy';
import { SHAPE_TREE_ELEMENT_TAGS, type AlternateContentBlock } from '../../utils/alternate-content';
import { GROUP_CHILD_TAGS } from './save-group-shape-xml';

/** Each of these fields can re-emit a relationship independently of rawXml.
 * Chart, diagram and ink part contents have separate relationship scopes. */
export const OWN_MARKUP_KEYS = [
	'rawXml',
	'rawMediaReferenceXml',
	'extLstXml',
	'extensionXml',
	'actionClick',
	'actionHover',
	'imageEffects',
	'shapeStyle',
	'textStyle',
	'textSegments',
	'tableData',
] as const;

/** A group's children are elements of their own; its markup also holds them. */
export const GROUP_CHILD_KEYS: ReadonlySet<string> = new Set([
	...GROUP_CHILD_TAGS,
	'mc:AlternateContent',
]);

const SMART_ART_ID_KEYS = [
	'dataRelId',
	'layoutRelId',
	'styleRelId',
	'colorsRelId',
	'drawingRelId',
] as const;

export const isRelationshipAttribute = (key: string): boolean =>
	key.startsWith('@_r:') ||
	key === '@_o:relid' ||
	key === 'soundRId' ||
	key === 'hyperlinkRId' ||
	key === 'imageRelId' ||
	key === 'originalImageRelId';

const EMPTY_IDS = new Set<string>();

function visitMarkup(
	node: unknown,
	skipKeys: ReadonlySet<string> | undefined,
	visit: (holder: XmlObject, key: string) => void,
	seen: WeakSet<object>,
): void {
	if (!node || typeof node !== 'object' || seen.has(node) || ArrayBuffer.isView(node)) return;
	// A run, its bullet and the paragraph default may share the same XML.
	// In a swap of rId1 and rId2 each holder must be changed exactly once.
	seen.add(node);
	if (Array.isArray(node)) {
		for (let i = 0; i < node.length; i++) visitMarkup(node[i], skipKeys, visit, seen);
		return;
	}
	const record = node as XmlObject;
	for (const key in record) {
		if (!Object.prototype.hasOwnProperty.call(record, key)) continue;
		if (skipKeys?.has(key)) continue;
		const value = record[key];
		if (typeof value === 'string' && isRelationshipAttribute(key)) {
			visit(record, key);
		} else if (value && typeof value === 'object') {
			visitMarkup(value, undefined, visit, seen);
		}
	}
}

/** Visit the relationship attributes in a single part's XML subtree. */
export function visitMarkupRelationships(
	node: XmlObject,
	visit: (holder: XmlObject, key: string) => void,
): void {
	visitMarkup(node, undefined, visit, new WeakSet());
}

function visitOwnMarkup(
	element: PptxElement,
	visit: (holder: XmlObject, key: string) => void,
): void {
	const skip = element.type === 'group' ? GROUP_CHILD_KEYS : undefined;
	const fields = element as unknown as Record<string, unknown>;
	const seen = new WeakSet<object>();
	for (const key of OWN_MARKUP_KEYS) {
		const raw = fields[key];
		if (raw === undefined) continue;
		if (
			(key === 'actionClick' || key === 'actionHover') &&
			raw &&
			typeof raw === 'object' &&
			!seen.has(raw) &&
			typeof (raw as XmlObject)['rId'] === 'string'
		)
			visit(raw as XmlObject, 'rId');
		visitMarkup(raw, key === 'rawXml' ? skip : undefined, visit, seen);
	}
}

/** The active branch is rebuilt from live elements. Only its non-shape
 * metadata and the inactive branches are additional sources of ids. */
function visitEnvelope(
	block: AlternateContentBlock,
	visit: (holder: XmlObject, key: string) => void,
): void {
	const seen = new WeakSet<object>();
	for (const key of ['mc:Choice', 'mc:Fallback']) {
		const value = block.rawAc[key];
		if (!value) continue;
		const branches = Array.isArray(value) ? value : [value];
		for (const [index, branch] of branches.entries()) {
			const selected =
				key === 'mc:Choice'
					? block.selectedBranch === 'choice' && index === (block.choiceIndex ?? 0)
					: block.selectedBranch === 'fallback';
			visitMarkup(branch, selected ? SHAPE_TREE_ELEMENT_TAGS : undefined, visit, seen);
		}
	}
}

/** Siblings from the same choice must still share a single envelope on the
 * receiving part. Never rewrite the original fallback, even if ids match. */
export type EnvelopeCopies = Map<AlternateContentBlock, AlternateContentBlock>;

/** In a multi-shape choice the inactive branch belongs to the envelope
 * once. Its parts must not be cloned once per visible sibling. */
export function envelopeIds(block: AlternateContentBlock): ReadonlySet<string> {
	const ids = new Set<string>();
	visitEnvelope(block, (holder, key) => {
		const id = holder[key] as string;
		if (id) ids.add(id);
	});
	return ids;
}

function bindEnvelope(
	element: PptxElement,
	renames: ReadonlyMap<string, string>,
	copies?: EnvelopeCopies,
) {
	const raw = element.rawXml;
	const block = raw && alternateContentBlocks.get(raw);
	if (!raw || !block) return;
	const previous = copies?.get(block);
	if (previous) {
		alternateContentBlocks.set(raw, previous);
		return;
	}
	const copy = { ...block, rawAc: packageSaveCopy(block.rawAc) };
	visitEnvelope(copy, (holder, key) => {
		const id = renames.get(holder[key] as string);
		if (id) holder[key] = id;
	});
	if (block.childRefs.length > 1) copies?.set(block, copy);
	alternateContentBlocks.set(raw, copy);
}

/** Typed id holders: the object and key of each id copy the model keeps outside markup. */
function typedIdHolders(element: PptxElement): Array<[Record<string, unknown>, string]> {
	if (element.type === 'chart' && element.chartData)
		return [[element.chartData as unknown as Record<string, unknown>, 'chartRelationshipId']];
	if (element.type === 'smartArt' && element.smartArtData) {
		const data = element.smartArtData as unknown as Record<string, unknown>;
		return SMART_ART_ID_KEYS.map((key) => [data, key]);
	}
	return [];
}

/** Every relationship id the element names on its own part. */
export function elementRelationshipIds(element: PptxElement): Set<string> {
	let ids: Set<string> | undefined;
	const collect = (holder: XmlObject, key: string) => {
		const value = holder[key] as string;
		if (value) {
			ids ??= new Set<string>();
			ids.add(value);
		}
	};
	visitOwnMarkup(element, collect);
	const alternate = element.rawXml && alternateContentBlocks.get(element.rawXml);
	if (alternate) visitEnvelope(alternate, collect);
	if (element.type === 'chart' && element.chartData) {
		const value = (element.chartData as unknown as Record<string, unknown>)['chartRelationshipId'];
		if (typeof value === 'string' && value) {
			ids ??= new Set<string>();
			ids.add(value);
		}
	} else if (element.type === 'smartArt' && element.smartArtData) {
		const data = element.smartArtData as unknown as Record<string, unknown>;
		for (let i = 0; i < SMART_ART_ID_KEYS.length; i++) {
			const value = data[SMART_ART_ID_KEYS[i]!];
			if (typeof value === 'string' && value) {
				ids ??= new Set<string>();
				ids.add(value);
			}
		}
	}
	return ids ?? EMPTY_IDS;
}

/**
 * Rename relationship ids on an element in place. The markup trees are copied first: clones share
 * them by reference (`clone-utils`), and the source element must keep its own ids.
 */
export function renameElementRelationshipIds(
	element: PptxElement,
	renames: ReadonlyMap<string, string>,
	envelopes?: EnvelopeCopies,
): void {
	const alternate = element.rawXml && alternateContentBlocks.has(element.rawXml);
	if (renames.size === 0 && !alternate) return;
	const fields = element as unknown as Record<string, unknown>;
	for (const key of OWN_MARKUP_KEYS)
		if (fields[key] !== undefined) fields[key] = packageSaveCopy(fields[key]);
	bindEnvelope(element, renames, envelopes);
	if (!renames.size) return;
	visitOwnMarkup(element, (holder, key) => {
		const renamed = renames.get(holder[key] as string);
		if (renamed) holder[key] = renamed;
	});
	for (const [holder, key] of typedIdHolders(element)) {
		const renamed = renames.get(holder[key] as string);
		if (renamed) holder[key] = renamed;
	}
}

/**
 * Record `part` as the relationship source of every element (group members too) that names ids.
 * Layout and master elements shown on a slide belong to their own part and are left alone.
 */
export function recordRelationshipSource(
	elements: readonly PptxElement[],
	part: string,
	template = false,
): void {
	for (const element of elements) {
		if (!template && isTemplateElementId(element.id)) continue;
		if (element.type === 'group') recordRelationshipSource(element.children, part, template);
		if (elementRelationshipIds(element).size > 0) element.relationshipSourcePath = part;
	}
}
