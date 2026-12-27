/**
 * Writes the objects of a notes page (`PptxSlide.notesShapes`) into its part.
 *
 * Only what the Notes Page view changes is written: where an object sits, objects that were
 * removed, text boxes that were added and the text of the part's own plain ones. Everything else
 * of the part stays as it is, including the objects the model does not hold (tables, groups,
 * charts).
 */
import type { PptxElement, PptxSlide, XmlObject } from '../../types';
import { notesTextBoxBody, notesTextBoxText } from '../../utils/notes-text-box';
import { isSharedSlide } from '../../utils/shared-model';
import { notesShapeRole } from '../runtime/notes-body-shapes';
import {
	asObject,
	clearNotesShapePlace,
	emu,
	isAddedNotesId,
	isAddedNotesShape,
	missingNode,
	nodeIdOf,
	nonVisual,
	placeNotesShape,
	textBoxNode,
} from './notes-page-shape-nodes';

/** An object of a notes part as it was last read or written. */
interface KnownShape {
	/** `p:cNvPr/@id` in the part. */
	nodeId: string;
	/** What is written for it ({@link shapeKey}). */
	key: string;
	/** False once a save removed it from the part. Its `nodeId` is not given to another object. */
	present: boolean;
}

/** By element id. An entry stays when its object is removed, so an undo can find its place. */
export type KnownNotesShapes = Map<string, KnownShape>;

/** The text of an object that the view can type in. */
const typedText = (element: PptxElement): string | undefined =>
	isAddedNotesShape(element) && 'text' in element
		? (element.text ?? '')
		: notesTextBoxText(element);

/** Objects made in the view are written whole, others where they sit and what was typed in them. */
function shapeKey(element: PptxElement): string {
	const { x, y, width, height } = element;
	const frame = width > 0 && height > 0 ? [x, y, width, height].map(emu).join() : '';
	const text = typedText(element);
	return text === undefined ? frame : `${frame}|${text}`;
}

/** The text in a {@link shapeKey}; undefined where the text is not the view's to write. */
const textOfKey = (key: string): string | undefined =>
	key.includes('|') ? key.slice(key.indexOf('|') + 1) : undefined;

const placeholderType = (node: XmlObject): string =>
	String(
		asObject(asObject(asObject(node['p:nvSpPr'])?.['p:nvPr'])?.['p:ph'])?.['@_type'] ?? '',
	).toLowerCase();

/** The slide picture and the notes: what every notes page has. */
const isPageHolder = (node: XmlObject): boolean =>
	placeholderType(node) === 'sldimg' || notesShapeRole(node) === 'body';

const nodesOf = (tree: XmlObject, tag: string): XmlObject[] =>
	tree[tag] === undefined ? [] : ([tree[tag]].flat() as XmlObject[]);

/** What the loader read, for {@link writeNotesPageShapes} to compare with. */
export function knownNotesShapes(elements: readonly PptxElement[]): KnownNotesShapes {
	const known: KnownNotesShapes = new Map();
	const used = new Set<string>();
	for (const element of elements) {
		const nodeId = nodeIdOf(element.rawXml);
		// Without an id of its own an object cannot be found again; it is left alone.
		if (!nodeId || used.has(nodeId)) continue;
		used.add(nodeId);
		known.set(element.id, { nodeId, key: shapeKey(element), present: true });
	}
	return known;
}

/**
 * The entry each element belongs to. A list that was not read by this loader (an older
 * collaboration room, a host's own copy) can name an object otherwise: its markup says which it is.
 */
function entryIds(
	elements: readonly PptxElement[],
	known: KnownNotesShapes | undefined,
): Map<PptxElement, string> {
	const own = new Set(elements.map(({ id }) => id));
	const byNode = new Map<string, string>();
	for (const [id, { nodeId, present }] of known ?? [])
		if (present && !own.has(id)) byNode.set(nodeId, id);
	return new Map(
		elements.map((element) => {
			const other =
				known?.has(element.id) || isAddedNotesShape(element) || /-at-\d+$/u.test(element.id)
					? undefined
					: byNode.get(nodeIdOf(element.rawXml));
			return [element, other ?? element.id];
		}),
	);
}

/**
 * The entries that stay. No list at all is a page nobody edited, or one whose first edit was
 * undone: then only what was added goes again.
 */
const keptIds = (
	elements: readonly PptxElement[] | undefined,
	entries: ReadonlyMap<PptxElement, string>,
	known: KnownNotesShapes | undefined,
): Set<string> =>
	new Set(
		elements ? entries.values() : [...(known?.keys() ?? [])].filter((id) => !isAddedNotesId(id)),
	);

/**
 * The objects that only the file of another person in a shared deck has. `tree` is the page as it is
 * here, if there is one; the slide picture and the notes are on every page.
 */
export function foreignNotesShapes(
	slide: PptxSlide,
	known?: KnownNotesShapes,
	tree?: XmlObject,
): PptxElement[] {
	if (!slide.notesShapes || !isSharedSlide(slide)) return [];
	const entries = entryIds(slide.notesShapes, known);
	const here = new Set(
		tree && [...nodesOf(tree, 'p:sp'), ...nodesOf(tree, 'p:pic')].map((node) => nodeIdOf(node)),
	);
	return slide.notesShapes.filter((element) => {
		const id = nodeIdOf(element.rawXml);
		return (
			id !== '' &&
			!isAddedNotesShape(element) &&
			!isPageHolder(element.rawXml!) &&
			!known?.has(entries.get(element)!) &&
			!here.has(id)
		);
	});
}

/** Whether `elements` say something else than the part does. */
export function notesShapesChanged(
	elements: readonly PptxElement[] | undefined,
	known: KnownNotesShapes | undefined,
): boolean {
	const entries = entryIds(elements ?? [], known);
	const ids = keptIds(elements, entries, known);
	for (const [id, { present }] of known ?? []) if (present && !ids.has(id)) return true;
	return (elements ?? []).some((element) => {
		const entry = known?.get(entries.get(element)!);
		if (!entry) return isAddedNotesShape(element);
		return !entry.present || entry.key !== shapeKey(element);
	});
}

/** Whether a notes body has to be made: it is empty until the notes are written into it. */
export function addsNotesBody(
	elements: readonly PptxElement[] | undefined,
	known: KnownNotesShapes | undefined,
): boolean {
	return Boolean(
		elements?.some(
			(element) =>
				isAddedNotesShape(element) &&
				element.placeholderType?.toLowerCase() === 'body' &&
				!known?.has(element.id),
		),
	);
}

/** `[x, y, cx, cy]` in EMU, or `undefined` for a node that sits where its master says. */
function authoredFrame(node: XmlObject): number[] | undefined {
	const transform = asObject(asObject(node['p:spPr'])?.['a:xfrm']);
	const [offset, size] = [asObject(transform?.['a:off']), asObject(transform?.['a:ext'])];
	return offset && size
		? [offset['@_x'], offset['@_y'], size['@_cx'], size['@_cy']].map(Number)
		: undefined;
}

/** The paragraphs of a text box as {@link textBoxNode} writes them, joined again. */
function plainText(node: XmlObject): string {
	const paragraphs = asObject(node['p:txBody'])?.['a:p'];
	return (paragraphs === undefined ? [] : [paragraphs].flat())
		.map((paragraph) =>
			[asObject(paragraph)?.['a:r'] ?? []]
				.flat()
				.map((run) => String(asObject(run)?.['a:t'] ?? ''))
				.join(''),
		)
		.join('\n');
}

/**
 * What a part holds whose state is not known: it is not as this session last read or wrote it.
 * Objects are found by their id in the part, and boxes made in the view by their text, so a save
 * neither adds one again nor loses a new place. `complete` is false when that leaves something
 * open: an object nobody named may have been removed, or belong to someone else.
 */
export function recoverNotesShapes(
	tree: XmlObject,
	elements: readonly PptxElement[],
): { known: KnownNotesShapes; complete: boolean } {
	const nodes = [...nodesOf(tree, 'p:sp'), ...nodesOf(tree, 'p:pic')];
	const known: KnownNotesShapes = new Map();
	const claimed = new Set<XmlObject>();
	let complete = true;
	for (const element of elements) {
		const added = isAddedNotesShape(element);
		if (added && element.placeholderType) continue;
		const text = added && 'text' in element ? (element.text ?? '') : '';
		const nodeId = nodeIdOf(element.rawXml);
		const node = nodes.find(
			(item) =>
				!claimed.has(item) &&
				(added
					? asObject(asObject(item['p:nvSpPr'])?.['p:cNvSpPr'])?.['@_txBox'] === '1' &&
						plainText(item) === text
					: nodeId !== '' && nodeIdOf(item) === nodeId),
		);
		if (!node) {
			complete &&= added;
			continue;
		}
		claimed.add(node);
		const frame = authoredFrame(node);
		const wanted = [element.x, element.y, element.width, element.height].map((value) =>
			Number(emu(value)),
		);
		// The model holds pixels; less than one is not a move. A place inherited from the master
		// cannot be told from a new one here.
		const same = !frame || frame.every((value, index) => Math.abs(value - wanted[index]!) < 9525);
		const own = shapeKey(element);
		const place = same ? own.split('|', 1)[0]! : frame.join();
		const isTyped = typedText(element) !== undefined;
		known.set(element.id, {
			nodeId: nodeIdOf(node),
			key: isTyped ? `${place}|${added ? text : plainText(node)}` : place,
			present: true,
		});
	}
	complete &&= nodes.every((node) => claimed.has(node) || isPageHolder(node));
	return { known, complete };
}

/** Every `p:cNvPr/@id` below `value`, to pick free ones. */
function highestId(value: unknown): number {
	if (typeof value !== 'object' || value === null) return 0;
	let highest = 0;
	for (const [key, child] of Object.entries(value)) {
		if (key === 'p:cNvPr') {
			const id = Number((child as XmlObject)?.['@_id']);
			if (Number.isSafeInteger(id)) highest = Math.max(highest, id);
		}
		highest = Math.max(highest, highestId(child));
	}
	return highest;
}

/**
 * Bring `tree` (the part's `p:spTree`) in line with `elements`, and return what it now holds.
 * `foreign` is the markup for {@link foreignNotesShapes}.
 */
export function writeNotesPageShapes(
	tree: XmlObject,
	elements: readonly PptxElement[] | undefined,
	known: KnownNotesShapes | undefined,
	foreign?: ReadonlyMap<PptxElement, XmlObject>,
): KnownNotesShapes {
	const next: KnownNotesShapes = new Map(known);
	const lists = { 'p:sp': nodesOf(tree, 'p:sp'), 'p:pic': nodesOf(tree, 'p:pic') };
	const byId = new Map<string, XmlObject>();
	// The first object with an id is the one the loader knows by it.
	for (const node of [...lists['p:sp'], ...lists['p:pic']])
		if (!byId.has(nodeIdOf(node))) byId.set(nodeIdOf(node), node);
	const entries = entryIds(elements ?? [], known);
	const ids = keptIds(elements, entries, known);
	const removed = new Set<XmlObject>();
	for (const [id, entry] of next) {
		// What an earlier save removed is gone already; its id may be another object's by now.
		if (ids.has(id) || !entry.present) continue;
		const node = byId.get(entry.nodeId);
		if (node && isPageHolder(node)) {
			// The page keeps its slide picture and its notes, in the notes master's place.
			clearNotesShapePlace(node);
			next.delete(id);
			continue;
		}
		if (node) removed.add(node);
		next.set(id, { ...entry, present: false });
	}
	let free = highestId(tree);
	for (const { nodeId } of next.values())
		if (Number.isSafeInteger(Number(nodeId))) free = Math.max(free, Number(nodeId));
	for (const element of elements ?? []) {
		const added = isAddedNotesShape(element);
		const entryId = entries.get(element)!;
		const entry = next.get(entryId);
		const brought = foreign?.get(element);
		// The place somebody gave the slide picture or the notes on a page that is new here.
		const holder =
			!known && !added && authoredFrame(element.rawXml ?? {}) && isPageHolder(element.rawXml!);
		if (!entry && !added && !brought && !holder) continue;
		const key = shapeKey(element);
		// An object that comes back gets its former id again, unless that is taken.
		let nodeId = entry && (entry.present || !byId.has(entry.nodeId)) ? entry.nodeId : undefined;
		let node = entry?.present ? byId.get(entry.nodeId) : undefined;
		if (!node && (holder || (added && element.placeholderType))) {
			// The part has this placeholder already, in its master's place.
			const role = element.placeholderType?.toLowerCase() || 'body';
			node = lists['p:sp'].find((shape) =>
				role === 'body' ? notesShapeRole(shape) === 'body' : placeholderType(shape) === role,
			);
			nodeId = node && nodeIdOf(node);
		}
		if (node && entry?.key === key) continue;
		if (!node) {
			nodeId ??= String((free += 1));
			node = brought ?? missingNode(element, nodeId);
			if (!node) continue;
			if (brought) nonVisual(node)!['@_id'] = nodeId;
			lists[node['p:nvPicPr'] ? 'p:pic' : 'p:sp'].push(node);
		} else if (added && !element.placeholderType && nodeId) {
			node['p:txBody'] = textBoxNode(nodeId, element)['p:txBody'];
		}
		// An object that comes back is made from the markup it was read with.
		const written = entry?.present ? textOfKey(entry.key) : undefined;
		if (!added && textOfKey(key) !== written) {
			const body = notesTextBoxBody(element);
			if (body) node['p:txBody'] = body;
		}
		if (!nodeId) continue;
		placeNotesShape(node, element);
		next.set(entryId, { nodeId, key, present: true });
	}
	for (const tag of ['p:sp', 'p:pic'] as const) {
		const kept = lists[tag].filter((node) => !removed.has(node));
		if (kept.length > 0) tree[tag] = kept;
		else delete tree[tag];
	}
	return next;
}

/**
 * A save changed the whole part after its objects were written (Strict markup, a repaired id): it
 * still says the same, so the next save must not take it for someone else's.
 */
export function rewrittenNotesShapes(
	known: KnownNotesShapes | undefined,
	ids: ReadonlyMap<string, string>,
): KnownNotesShapes | undefined {
	if (!known || ids.size === 0) return known;
	return new Map(
		[...known].map(([id, entry]) => [
			id,
			{ ...entry, nodeId: (entry.present && ids.get(entry.nodeId)) || entry.nodeId },
		]),
	);
}
