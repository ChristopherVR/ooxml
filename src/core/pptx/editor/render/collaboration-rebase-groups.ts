/**
 * collaboration-rebase-groups.ts: merge the elements of a slide when someone grouped or ungrouped
 * shapes, which moves them between the slide's list and a group's `children`.
 *
 * Shapes are matched by id wherever they live, so nobody's text is lost and no shape is there twice.
 * A local grouping is kept when the room still has the shapes it took as they were. Otherwise the
 * room's structure stays and only the other local edits are applied to it: a group's shapes are
 * placed relative to it, so half of a grouping would put them somewhere else.
 */
import { deepEqual } from '../../../opc/model-equality';

type Rec = Record<string, unknown>;
export type Item = Rec & { id: string };

/** Field names that say where a shape is, which is relative to the group it is in. */
const PLACE = ['x', 'y', 'width', 'height', 'xEmu', 'yEmu', 'widthEmu', 'heightEmu', 'rotation'];

interface Node {
	item: Item;
	/** The id of the group the item is in, '' for the slide itself. */
	parent: string;
}
type Tree = Map<string, Node>;

const childrenOf = (item: Rec): Item[] | undefined =>
	item.type === 'group' && Array.isArray(item.children) ? (item.children as Item[]) : undefined;

/** Every item by id, or undefined when one has no id or an id is there twice. */
function treeOf(items: readonly Item[], parent = '', tree: Tree = new Map()): Tree | undefined {
	for (const item of items) {
		if (typeof item?.id !== 'string' || tree.has(item.id)) {
			return undefined;
		}
		tree.set(item.id, { item, parent });
		const children = childrenOf(item);
		if (children && !treeOf(children, item.id, tree)) {
			return undefined;
		}
	}
	return tree;
}

/** The ids `next` holds in another group than `base` did. */
const regrouped = (base: Tree, next: Tree): string[] =>
	[...base].flatMap(([id, { parent }]) => {
		const now = next.get(id);
		return now && now.parent !== parent ? [id] : [];
	});

const samePlace = (a: Rec, b: Rec): boolean => PLACE.every((key) => a[key] === b[key]);

const withPlace = (item: Item, place: Rec): Item => {
	const result: Item = { ...item };
	for (const key of PLACE) {
		if (place[key] === undefined) {
			delete result[key];
		} else {
			result[key] = place[key];
		}
	}
	return result;
};

const ownFields = ({ children: _children, ...own }: Item): Rec => own;

/** Whether the room still has everything the local grouping moved as it was. */
function roomAllows(moved: readonly string[], base: Tree, local: Tree, room: Tree): boolean {
	const shapesStay = moved.every((id) => {
		const before = base.get(id)!;
		const now = room.get(id);
		return now?.parent === before.parent && samePlace(now.item, before.item);
	});
	// A group taken apart must be the one this person saw.
	const opened = new Set(moved.map((id) => base.get(id)!.parent));
	return (
		shapesStay &&
		[...opened].every((id) => {
			const before = base.get(id)?.item;
			const now = room.get(id)?.item;
			if (!before || local.has(id)) {
				return true;
			}
			const ids = (item: Item): string[] => (childrenOf(item) ?? []).map((child) => child.id);
			return (
				now !== undefined &&
				deepEqual(ownFields(before), ownFields(now)) &&
				deepEqual(ids(before).sort(), ids(now).sort())
			);
		})
	);
}

/** Merge one item by id; `undefined` children are merged by the caller. */
export type MergeItem = (base: Item, local: Item, room: Item) => Item;
/** Gives an item its place in the merged list: what collaborators did to it is in the result. */
export type Carry = (item: Item) => Item;

function carryInto(base: Tree, room: Tree, merge: MergeItem): Carry {
	const carry: Carry = (item) => {
		const before = base.get(item.id)?.item;
		const now = room.get(item.id)?.item;
		if (before && now) {
			return merge(before, item, now);
		}
		const children = childrenOf(item);
		return children ? { ...item, children: children.map(carry) } : item;
	};
	return carry;
}

/** The room's structure, with the local edits to the items in it. */
function followRoom(
	roomItems: readonly Item[],
	localItems: readonly Item[],
	base: Tree,
	local: Tree,
	room: Tree,
	merge: MergeItem,
): Item[] {
	// New local items go to the nearest container the room has, after the item they followed.
	const added = new Map<string, { item: Item; after: string | undefined }[]>();
	const collect = (items: readonly Item[], target: string, dx: number, dy: number): void => {
		let after: string | undefined;
		for (const item of items) {
			const children = childrenOf(item);
			const isNew = !base.has(item.id) && !room.has(item.id);
			const tree = children && treeOf(children);
			const wraps = isNew && tree !== undefined && [...tree.keys()].some((id) => base.has(id));
			const at = (value: unknown, by: number): unknown =>
				typeof value === 'number' ? value + by : value;
			if (wraps) {
				collect(children ?? [], target, dx + Number(item.x || 0), dy + Number(item.y || 0));
			} else if (isNew) {
				const placed = dx || dy ? { ...item, x: at(item.x, dx), y: at(item.y, dy) } : item;
				if (placed !== item) {
					delete (placed as Rec).xEmu;
					delete (placed as Rec).yEmu;
				}
				added.set(target, [...(added.get(target) ?? []), { item: placed, after }]);
			} else if (children && room.has(item.id)) {
				collect(children, item.id, 0, 0);
			}
			after = item.id;
		}
	};
	collect(localItems, '', 0, 0);

	const opened = (item: Item): boolean =>
		(childrenOf(item) ?? []).some((child) => local.has(child.id));
	const follow = (items: readonly Item[], parent: string): Item[] => {
		const result = items.flatMap((item) => {
			const before = base.get(item.id);
			const own = local.get(item.id);
			if (before && !own && !opened(before.item)) {
				return [];
			}
			const children = childrenOf(item);
			const kept = children && follow(children, item.id);
			if (children?.length && kept?.length === 0) {
				return [];
			}
			let merged = item;
			if (before && own) {
				const stayed = own.parent === before.parent && parent === before.parent;
				const mine = stayed ? own.item : withPlace(own.item, before.item);
				// The children are merged above, so all three have the room's here.
				const alike = (version: Item): Item =>
					children ? { ...version, children: item.children } : version;
				merged = merge(alike(before.item), alike(mine), item);
			}
			const same = kept?.every((child, index) => child === children?.[index]);
			return [
				kept && !(same && kept.length === children?.length)
					? { ...merged, children: kept }
					: merged,
			];
		});
		for (const { item, after } of added.get(parent) ?? []) {
			const at = result.findIndex((entry) => entry.id === after);
			result.splice(after === undefined ? 0 : at < 0 ? result.length : at + 1, 0, item);
		}
		return result;
	};
	return follow(roomItems, '');
}

/**
 * The merged elements when anyone regrouped shapes, as a whole list or as the `carry` the ordinary
 * merge applies to items that are new in a list. Undefined when nobody did.
 */
export function rebaseGroups(
	base: readonly Item[],
	local: readonly Item[],
	room: readonly Item[],
	merge: MergeItem,
): { items: Item[] } | { carry: Carry } | undefined {
	const [before, mine, theirs] = [treeOf(base), treeOf(local), treeOf(room)];
	if (!before || !mine || !theirs) {
		return undefined;
	}
	const moved = regrouped(before, mine);
	const movedThere = regrouped(before, theirs);
	if (moved.length === 0 && movedThere.length === 0) {
		return undefined;
	}
	return movedThere.length === 0 && roomAllows(moved, before, mine, theirs)
		? { carry: carryInto(before, theirs, merge) }
		: { items: followRoom(room, local, before, mine, theirs, merge) };
}
