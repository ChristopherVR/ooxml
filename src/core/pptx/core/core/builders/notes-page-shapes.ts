/**
 * Writes the objects of a notes page (`PptxSlide.notesShapes`) into its part.
 *
 * Only what the Notes Page view changes is written: where an object sits, objects that were
 * removed and text boxes that were added. Everything else of the part stays as it is, including
 * the objects the model does not hold (tables, groups, charts).
 */
import type { PptxElement, XmlObject } from '../../types';
import { notesShapeRole } from '../runtime/notes-body-shapes';

const EMU_PER_PIXEL = 9525;
/** The ids of objects the Notes Page view made (`render/notes/notes-page-objects.ts`). */
const ADDED = 'notes-added-';

/** An object of a notes part as it was last read or written. */
interface KnownShape {
	/** `p:cNvPr/@id` in the part. */
	nodeId: string;
	/** What is written for it ({@link shapeKey}). */
	key: string;
	/** False once a save removed it from the part. */
	present: boolean;
}

/** By element id. An entry stays when its object is removed, so an undo can find its place. */
export type KnownNotesShapes = Map<string, KnownShape>;

const emu = (pixels: number): string => String(Math.round(pixels * EMU_PER_PIXEL));

/** Objects made in the view are written whole, others only where they sit. */
function shapeKey(element: PptxElement): string {
	const { x, y, width, height } = element;
	const frame = width > 0 && height > 0 ? [x, y, width, height].map(emu).join() : '';
	return element.id.startsWith(ADDED) && 'text' in element
		? `${frame}|${element.text ?? ''}`
		: frame;
}

function nonVisual(node: XmlObject | undefined): XmlObject | undefined {
	const properties = (node?.['p:nvSpPr'] ?? node?.['p:nvPicPr']) as XmlObject | undefined;
	return properties?.['p:cNvPr'] as XmlObject | undefined;
}

const nodesOf = (tree: XmlObject, tag: string): XmlObject[] =>
	tree[tag] === undefined ? [] : ([tree[tag]].flat() as XmlObject[]);

/** What the loader read, for {@link writeNotesPageShapes} to compare with. */
export function knownNotesShapes(elements: readonly PptxElement[]): KnownNotesShapes {
	const known: KnownNotesShapes = new Map();
	const used = new Set<string>();
	for (const element of elements) {
		const nodeId = String(nonVisual(element.rawXml)?.['@_id'] ?? '');
		// Without an id of its own an object cannot be found again; it is left alone.
		if (!nodeId || used.has(nodeId)) continue;
		used.add(nodeId);
		known.set(element.id, { nodeId, key: shapeKey(element), present: true });
	}
	return known;
}

/** Whether `elements` say something else than the part does. */
export function notesShapesChanged(
	elements: readonly PptxElement[] | undefined,
	known: KnownNotesShapes | undefined,
): boolean {
	if (!elements) return false;
	const ids = new Set(elements.map(({ id }) => id));
	for (const [id, { present }] of known ?? []) if (present && !ids.has(id)) return true;
	return elements.some((element) => {
		const entry = known?.get(element.id);
		if (!entry) return element.id.startsWith(ADDED);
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
			({ id, placeholderType }) =>
				id.startsWith(ADDED) && placeholderType?.toLowerCase() === 'body' && !known?.has(id),
		),
	);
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

function place(node: XmlObject, element: PptxElement): void {
	const { 'a:xfrm': authored, ...rest } = (node['p:spPr'] || {}) as XmlObject;
	if (!(element.width > 0 && element.height > 0)) {
		// Back to the notes master's place.
		node['p:spPr'] = rest;
		return;
	}
	node['p:spPr'] = {
		'a:xfrm': {
			...((authored || {}) as XmlObject),
			'a:off': { '@_x': emu(element.x), '@_y': emu(element.y) },
			'a:ext': { '@_cx': emu(element.width), '@_cy': emu(element.height) },
		},
		...rest,
	};
}

function placeholderNode(id: string, type: string): XmlObject {
	const picture = type === 'sldimg';
	return {
		'p:nvSpPr': {
			'p:cNvPr': {
				'@_id': id,
				'@_name': `${picture ? 'Slide Image' : 'Notes'} Placeholder ${id}`,
			},
			'p:cNvSpPr': picture
				? { 'a:spLocks': { '@_noGrp': '1', '@_noRot': '1', '@_noChangeAspect': '1' } }
				: {},
			'p:nvPr': {
				'p:ph': picture ? { '@_type': 'sldImg' } : { '@_type': 'body', '@_idx': '1' },
			},
		},
		'p:spPr': {},
		...(picture
			? {}
			: { 'p:txBody': { 'a:bodyPr': {}, 'a:lstStyle': {}, 'a:p': { 'a:endParaRPr': {} } } }),
	};
}

function textBoxNode(id: string, element: PptxElement): XmlObject {
	const text = 'text' in element ? (element.text ?? '') : '';
	return {
		'p:nvSpPr': {
			'p:cNvPr': { '@_id': id, '@_name': `TextBox ${id}` },
			'p:cNvSpPr': { '@_txBox': '1' },
			'p:nvPr': {},
		},
		'p:spPr': { 'a:prstGeom': { '@_prst': 'rect', 'a:avLst': {} }, 'a:noFill': {} },
		'p:txBody': {
			'a:bodyPr': { '@_wrap': 'square', '@_rtlCol': '0' },
			'a:lstStyle': {},
			'a:p': text
				.split('\n')
				.map((line) =>
					line
						? { 'a:r': { 'a:rPr': { '@_lang': 'en-US' }, 'a:t': line } }
						: { 'a:endParaRPr': { '@_lang': 'en-US' } },
				),
		},
	};
}

/** A node for an object the part does not hold, or `undefined` when it cannot be made here. */
function missingNode(element: PptxElement, id: string): XmlObject | undefined {
	const role = element.placeholderType?.toLowerCase();
	if (element.id.startsWith(ADDED)) {
		return role ? placeholderNode(id, role) : textBoxNode(id, element);
	}
	// Removed by an earlier save and brought back by an undo.
	if (!element.rawXml) return undefined;
	const node = structuredClone(element.rawXml);
	const properties = nonVisual(node);
	if (!properties) return undefined;
	properties['@_id'] = id;
	return node;
}

/** Bring `tree` (the part's `p:spTree`) in line with `elements`, and return what it now holds. */
export function writeNotesPageShapes(
	tree: XmlObject,
	elements: readonly PptxElement[],
	known: KnownNotesShapes | undefined,
): KnownNotesShapes {
	const next: KnownNotesShapes = new Map(known);
	const lists = { 'p:sp': nodesOf(tree, 'p:sp'), 'p:pic': nodesOf(tree, 'p:pic') };
	const byId = new Map(
		[...lists['p:sp'], ...lists['p:pic']].map((node) => [
			String(nonVisual(node)?.['@_id'] ?? ''),
			node,
		]),
	);
	const ids = new Set(elements.map(({ id }) => id));
	const removed = new Set<XmlObject>();
	for (const [id, entry] of next) {
		if (ids.has(id)) continue;
		const node = byId.get(entry.nodeId);
		if (node) removed.add(node);
		next.set(id, { ...entry, present: false });
	}
	let free = highestId(tree);
	for (const element of elements) {
		const added = element.id.startsWith(ADDED);
		const entry = next.get(element.id);
		if (!entry && !added) continue;
		const key = shapeKey(element);
		let nodeId = entry?.nodeId;
		let node = nodeId === undefined ? undefined : byId.get(nodeId);
		if (!node && added && element.placeholderType) {
			// The part has this placeholder already, in its master's place.
			const role = element.placeholderType.toLowerCase();
			node = lists['p:sp'].find((shape) => {
				const type = String(
					(
						((shape['p:nvSpPr'] as XmlObject | undefined)?.['p:nvPr'] as XmlObject | undefined)?.[
							'p:ph'
						] as XmlObject | undefined
					)?.['@_type'] ?? '',
				).toLowerCase();
				return role === 'body' ? notesShapeRole(shape) === 'body' : type === role;
			});
			nodeId = node && String(nonVisual(node)?.['@_id'] ?? '');
		}
		if (node && entry?.key === key) continue;
		if (!node) {
			nodeId ??= String((free += 1));
			node = missingNode(element, nodeId);
			if (!node) continue;
			lists[node['p:nvPicPr'] ? 'p:pic' : 'p:sp'].push(node);
		} else if (added && !element.placeholderType && nodeId) {
			node['p:txBody'] = textBoxNode(nodeId, element)['p:txBody'];
		}
		if (!nodeId) continue;
		place(node, element);
		next.set(element.id, { nodeId, key, present: true });
	}
	for (const tag of ['p:sp', 'p:pic'] as const) {
		const kept = lists[tag].filter((node) => !removed.has(node));
		if (kept.length > 0) tree[tag] = kept;
		else delete tree[tag];
	}
	return next;
}
