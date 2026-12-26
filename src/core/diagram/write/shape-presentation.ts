/**
 * The presentation points of a drawing's shapes. Every `dsp:sp` names one presentation point of
 * the data part and no two may name the same: an item of a hierarchy is drawn as a background and a
 * text shape, each with a point of its own. A shape takes the point the file already has for its
 * data point and layout node; only a shape the file has none for gets a new one.
 */
import { NS, buildXml, first } from '../../xml/index';
import { readPresentationTree, type PresentationPoint } from './presentation-tree';

/** What a drawing shape shows, as far as the layout that made it says. */
export interface ShapePresentation {
	/** The shape's id: a presentation point's own when the shape was read from a file. */
	id: string;
	/**
	 * The data point it was laid out for: a node, the document, or a transition, by its own id or as
	 * `<node id>#sibTrans` / `<node id>#parTrans` when its connection does not name it yet.
	 */
	pointId?: string | undefined;
	/** The layout node (`dgm:layoutNode/@name`) that draws it. */
	role?: string | undefined;
	/** The node whose text it shows, or that it belongs to when the layout names no point. */
	nodeId?: string | undefined;
	/**
	 * The node whose text it shows, which can be another than the point it was laid out for: a tile
	 * laid out for the document. PowerPoint uses no drawing that has text on a point presenting none.
	 */
	textOf?: string | undefined;
	styleLabel?: string | undefined;
}

const TRANSITION = /^(?<node>.*)#(?<kind>parTrans|sibTrans)$/u;

/**
 * Finds or adds the presentation point of each shape; `ids` follows the order of `shapes` and holds
 * no id twice, nor one of `taken` (the points of the drawing's connector lines). A shape of no node
 * is the arrow that follows the node at its position, as a process or cycle draws them. A point an
 * earlier layout left for the same data point is taken over under the new layout node's name. With
 * `restructured` (the nodes moved since the tree was made) PowerPoint is told to make it anew.
 */
export function withShapePresentations(
	dataXml: string,
	shapes: readonly ShapePresentation[],
	createModelId: () => string,
	taken: readonly (string | undefined)[] = [],
	restructured = false,
): { dataXml: string; ids: (string | undefined)[] } {
	if (shapes.length === 0) return { dataXml, ids: [] };
	const tree = readPresentationTree(dataXml);
	if (!tree) return { dataXml, ids: shapes.map(() => undefined) };
	const claimed = new Set(taken);
	const ids: (string | undefined)[] = shapes.map(() => undefined);
	const byId = new Map(tree.presentations.map((point) => [point.id, point]));
	const byOwner = new Map<string, PresentationPoint[]>();
	for (const point of tree.presentations) {
		const owned = byOwner.get(point.owner);
		if (owned) owned.push(point);
		else byOwner.set(point.owner, [point]);
	}

	const pointOf = (id: string | undefined): string | undefined => {
		if (!id) return undefined;
		if (tree.ids.has(id)) return byId.has(id) ? undefined : id;
		if (id === '__doc__') return tree.docId;
		const { node, kind } = TRANSITION.exec(id)?.groups ?? {};
		const edge = node === undefined ? undefined : tree.transitions.get(node);
		const transition = kind === 'parTrans' ? edge?.parTrans : edge?.sibTrans;
		return transition && tree.ids.has(transition) ? transition : undefined;
	};
	// By node, in point order: the connections of a file PowerPoint saved are in no order.
	const arrows = [...tree.ids].flatMap((id) => {
		const sibTrans = tree.transitions.get(id)?.sibTrans;
		return sibTrans && tree.ids.has(sibTrans) ? [sibTrans] : [];
	});
	let arrow = 0;
	const wanted = shapes.map((shape) => {
		const owner = pointOf(shape.pointId) ?? pointOf(shape.nodeId) ?? byId.get(shape.id)?.owner;
		if (owner) return { owner, role: shape.role, styleLabel: shape.styleLabel };
		const transition = arrows[arrow++];
		return {
			owner: transition ?? tree.docId ?? '',
			role: transition ? 'sibTrans' : 'background',
			styleLabel: shape.styleLabel ?? 'sibTrans2D1',
		};
	});

	let changed = false;
	const claim = (index: number, point: PresentationPoint | undefined): boolean => {
		if (!point || claimed.has(point.id)) return false;
		claimed.add(point.id);
		ids[index] = point.id;
		if (tree.release(point.id)) changed = true;
		return true;
	};
	const free = (index: number, accept: (point: PresentationPoint) => boolean) =>
		byOwner.get(wanted[index]!.owner)?.find((point) => !claimed.has(point.id) && accept(point));
	const pending = (visit: (index: number) => void) =>
		shapes.forEach((_, index) => {
			if (!ids[index]) visit(index);
		});
	// The surest match first, for every shape, so none takes the point another one names.
	pending((index) => claim(index, byId.get(shapes[index]!.id)));
	pending((index) => {
		const { role } = wanted[index]!;
		if (role)
			claim(
				index,
				free(index, (point) => point.role === role),
			);
	});
	const takeOver = (index: number, point: PresentationPoint | undefined) => {
		if (!claim(index, point)) return;
		const { owner, role, styleLabel } = wanted[index]!;
		const set = first(point!.element, 'prSet', NS.dgm);
		if (role && role !== point!.role) {
			set?.setAttribute('presName', role);
			if (styleLabel) set?.setAttribute('presStyleLbl', styleLabel);
			changed = true;
		}
		if (shapes[index]!.nodeId === owner && tree.present(owner, point!.id, createModelId))
			changed = true;
	};
	pending((index) => {
		const { styleLabel } = wanted[index]!;
		if (styleLabel)
			takeOver(
				index,
				free(index, (point) => point.styleLabel === styleLabel),
			);
	});
	// A container (`hierRoot1`, `composite`) has no style label and is never a shape's point.
	pending((index) =>
		takeOver(
			index,
			free(index, (point) => point.styleLabel !== ''),
		),
	);

	// Only a transition or the node whose text it shows is tied to a shape by a `presOf` edge.
	const nodes = new Set(tree.transitions.keys());
	const totals = new Map<string, number>();
	for (const { styleLabel } of tree.presentations)
		totals.set(styleLabel, (totals.get(styleLabel) ?? 0) + 1);
	const added: { index: number; label: string; order: number }[] = [];
	pending((index) => {
		const label = wanted[index]!.styleLabel ?? 'node1';
		const order = totals.get(label) ?? 0;
		totals.set(label, order + 1);
		added.push({ index, label, order });
	});
	for (const { index, label, order } of added) {
		const { owner, role } = wanted[index]!;
		const id = createModelId();
		ids[index] = id;
		changed = true;
		tree.add(
			{
				id,
				owner,
				role: role ?? 'node',
				styleLabel: label,
				index: order,
				count: totals.get(label)!,
				unlinked: owner === tree.docId || (nodes.has(owner) && owner !== shapes[index]!.nodeId),
			},
			createModelId,
		);
	}
	shapes.forEach(({ textOf }, index) => {
		const id = ids[index];
		if (id && textOf && tree.transitions.has(textOf) && tree.present(textOf, id, createModelId))
			changed = true;
	});
	if (restructured && tree.restart(createModelId)) changed = true;
	return { dataXml: changed ? buildXml(tree.doc) : dataXml, ids };
}
