/**
 * The shapes this session added to a layout or master through a slide's inherited shapes.
 *
 * An undo or a redo brings back another object for the same shape, with the markup, shape id and
 * relationships it had then. Matching that by shape id and name finds nothing, or the shape it was
 * copied from. So the node each added shape has in its part is kept here by element id: whatever
 * object the shape comes back as takes that node's place.
 *
 * @module core/core/runtime/added-template-shapes
 */
import type { PptxElement, PptxSlide, XmlObject } from '../../types';
import { isTemplateElementId } from '../../utils/group-ops';
import { remapShapeIdReferences, visitXmlObjects } from '../../utils/shape-ids';
import { giveFreeShapeIds } from './inherited-element-parts';

interface AddedShape {
	readonly part: string;
	readonly id: string;
	/** Every node the shape has had there: one of these is at home, any other is a copy. */
	readonly nodes: WeakSet<XmlObject>;
	/** Shape ids of the copied markup and what they became in the part. */
	readonly renamed: Map<string, string>;
	/** The node in the part, or undefined while the addition is undone. */
	node: XmlObject | undefined;
	tag: string;
	/** The slide whose list the shape was in when it was last written. */
	slide: string;
	/** Whether the shape's absence from that list still means that it was taken back. */
	removable: boolean;
}

const TAG_BY_NON_VISUAL = [
	['p:nvSpPr', 'p:sp'],
	['p:nvPicPr', 'p:pic'],
	['p:nvCxnSpPr', 'p:cxnSp'],
	['p:nvGrpSpPr', 'p:grpSp'],
	['p:nvGraphicFramePr', 'p:graphicFrame'],
] as const;

/** The tag of a written shape: a picture can be a `p:sp` with a picture fill. */
export const shapeTreeTagOf = (shape: XmlObject): string | undefined =>
	TAG_BY_NON_VISUAL.find(([key]) => key in shape)?.[1];

const nodesOf = (tree: XmlObject, tag: string): XmlObject[] => {
	const value = tree[tag];
	return (Array.isArray(value) ? [...value] : value ? [value] : []) as XmlObject[];
};

function renameShapeIds(shape: XmlObject, renamed: ReadonlyMap<string, string>): void {
	if (renamed.size === 0) return;
	visitXmlObjects(shape, (node, tag) => {
		const id = tag.endsWith(':cNvPr') ? renamed.get(String(node['@_id'] ?? '')) : undefined;
		if (id) node['@_id'] = id;
	});
	remapShapeIdReferences(shape, renamed);
}

export interface AddedShapeTarget {
	part: string;
	id: string;
	slide: string;
	tree: XmlObject;
	/** The tag for a shape whose markup does not say it. */
	tag: string;
}

export class AddedTemplateShapes {
	private readonly shapes = new Map<string, AddedShape>();

	reset(): void {
		this.shapes.clear();
	}

	private find(part: string, id: string): AddedShape | undefined {
		return this.shapes.get(`${part}\n${id}`);
	}

	has(part: string, id: string): boolean {
		return this.find(part, id) !== undefined;
	}

	/** Whether `element`'s markup never was in `part`: it still is what the shape was copied from. */
	isCopy(part: string, element: PptxElement): boolean {
		const raw = element.rawXml as XmlObject | undefined;
		return raw !== undefined && !this.find(part, element.id)?.nodes.has(raw);
	}

	/** Put the written `shape` in the part, in the place of the node the shape had there. */
	attach(shape: XmlObject, { part, id, slide, tree, tag: fallback }: AddedShapeTarget): void {
		const tag = shapeTreeTagOf(shape) ?? fallback;
		let added = this.find(part, id);
		if (!added) {
			added = {
				part,
				id,
				nodes: new WeakSet(),
				renamed: new Map(),
				node: undefined,
				tag,
				slide,
				removable: true,
			};
			this.shapes.set(`${part}\n${id}`, added);
		}
		added.slide = slide;
		const known = added.nodes.has(shape);
		const siblings = nodesOf(tree, tag);
		if (!siblings.includes(shape)) {
			const at = added.node ? siblings.indexOf(added.node) : -1;
			if (at >= 0) siblings.splice(at, 1);
			else if (added.node && added.tag !== tag) {
				tree[added.tag] = nodesOf(tree, added.tag).filter((node) => node !== added.node);
			}
			tree[tag] = siblings;
			if (!known) renameShapeIds(shape, added.renamed);
			for (const [from, to] of giveFreeShapeIds(shape, tree)) {
				for (const [first, last] of added.renamed) if (last === from) added.renamed.set(first, to);
				if (!known) added.renamed.set(from, to);
			}
			siblings.splice(at >= 0 ? at : siblings.length, 0, shape);
		}
		added.nodes.add(shape);
		added.node = shape;
		added.tag = tag;
	}

	/**
	 * Inherited shapes were handed out again. A list built from those does not name the shapes
	 * added here by their own id, so a missing one says nothing any more.
	 */
	keepAll(): void {
		for (const added of this.shapes.values()) added.removable = false;
	}

	/**
	 * The added shapes whose addition was undone (or that were deleted) since the last save, taken
	 * off the record. Only certain ones: the slide is still there, on the same part, listing other
	 * inherited shapes, and no slide shows the shape under any id.
	 */
	takeUndone(
		slides: readonly PptxSlide[],
		partOf: (slide: PptxSlide, elementId: string) => string | undefined,
	): Array<{ part: string; id: string; tag: string; node: XmlObject }> {
		const undone: Array<{ part: string; id: string; tag: string; node: XmlObject }> = [];
		for (const added of this.shapes.values()) {
			const { part, id, node, tag } = added;
			if (!node || !added.removable) continue;
			const slide = slides.find((candidate) => candidate.id === added.slide);
			if (!slide || partOf(slide, id) !== part) continue;
			const listsInherited = slide.elements.some(
				(element) =>
					isTemplateElementId(element.id) && !this.has(partOf(slide, element.id) ?? '', element.id),
			);
			if (!listsInherited) continue;
			if (slides.some(({ elements }) => elements.some((el) => el.id === id || el.rawXml === node)))
				continue;
			added.node = undefined;
			undone.push({ part, id, tag, node });
		}
		return undone;
	}
}
