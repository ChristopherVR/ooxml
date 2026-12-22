/**
 * Layout and master shapes edited while a slide is shown.
 *
 * With "edit template" on, a slide's element list also holds the shapes it inherits, and what is
 * pasted among them gets a `layout-` / `master-` id. The slide writer writes those into the layout
 * or master, so every relationship they name has to be one of that part, never one of the slide or
 * of the template they were copied from.
 *
 * @module core/core/runtime/inherited-element-parts
 */
import { relativePartTarget } from '../../../../opc/clone-part-graph';
import { relationshipsPartFor } from '../../../../opc/relationships';
import type { PptxElement, PptxSlide, XmlObject } from '../../types';
import { shapeTreeIds } from '../../services/animation-raw-timing-prune';
import { isTemplateElementId } from '../../utils/group-ops';
import {
	MAX_SHAPE_ID,
	parseShapeId,
	remapShapeIdReferences,
	visitXmlObjects,
} from '../../utils/shape-ids';
import { PptxSlideRelationshipRegistry } from '../builders';
import type { ElementPart } from './element-part-binding';
import { packageSaveCopy } from './package-save-copy';
import type { SaveSlideContext } from './PptxHandlerRuntimeSaveElementEmbedding';

function readElsewhere(element: PptxElement, part: string): boolean {
	if (element.relationshipSourcePath && element.relationshipSourcePath !== part) return true;
	return element.type === 'group' && element.children.some((child) => readElsewhere(child, part));
}

/**
 * A pasted connector is glued to nothing outside what was pasted: the shape id it names means
 * another shape, or none, in the part it is written into.
 */
export function dropOutsideConnections(element: PptxElement): void {
	const raw = element.rawXml as XmlObject | undefined;
	const native = raw ? shapeTreeIds({ 'p:pasted': raw }).all : new Set<string>();
	const inside = new Set<string>(native);
	const members: PptxElement[] = [];
	const collect = (member: PptxElement): void => {
		members.push(member);
		inside.add(member.id);
		if (member.shapeId !== undefined) inside.add(member.shapeId);
		if (member.type === 'group') member.children.forEach(collect);
	};
	collect(element);
	for (const member of members) {
		const style = member.type === 'connector' ? member.shapeStyle : undefined;
		if (member.type !== 'connector' || !style) continue;
		const next = { ...style };
		for (const key of ['connectorStartConnection', 'connectorEndConnection'] as const) {
			const target = style[key]?.shapeId;
			if (target && !inside.has(target)) next[key] = null;
		}
		member.shapeStyle = next;
	}
	visitXmlObjects(raw, (node, tag) => {
		if (!tag.endsWith(':cNvCxnSpPr')) return;
		for (const key of ['a:stCxn', 'a:endCxn']) {
			const end = node[key] as XmlObject | undefined;
			if (end && !native.has(String(end['@_id'] ?? ''))) delete node[key];
		}
	});
}

/**
 * The inherited shapes this save writes into a part other than the one they were read from, or
 * that are copies of a shape of that same part (`isCopy`), by that part. Their markup is detached
 * from its source here. The objects stay the caller's own: the writer keeps the attached node on
 * them, by which the next save finds the shape again.
 *
 * `needsWrite` serializes the element, so it is asked last: the shapes a deck was loaded with are
 * at home in their part and never get that far.
 */
export function inheritedElementParts(
	slides: readonly PptxSlide[],
	partOf: (slide: PptxSlide, elementId: string) => string | undefined,
	needsWrite: (element: PptxElement) => boolean,
	isCopy: (part: string, element: PptxElement) => boolean,
	onCopy: (element: PptxElement) => void = () => {},
): ElementPart[] {
	const parts = new Map<string, Set<PptxElement>>();
	for (const slide of slides) {
		for (const element of slide.elements) {
			if (!isTemplateElementId(element.id)) continue;
			const part = partOf(slide, element.id);
			if (!part) continue;
			const copy = isCopy(part, element);
			if ((!copy && !readElsewhere(element, part)) || !needsWrite(element)) continue;
			const elements = parts.get(part) ?? new Set();
			parts.set(part, elements);
			if (elements.has(element)) continue;
			if (copy) onCopy(element);
			Object.assign(element, packageSaveCopy(element));
			if (copy) dropOutsideConnections(element);
			elements.add(element);
		}
	}
	return Array.from(parts, ([id, elements]) => ({
		id,
		elements: [...elements],
		template: true as const,
		inherited: true as const,
	}));
}

/** The save context of a layout or master, for the inherited shapes of one slide. */
export interface InheritedPartContext {
	readonly context: SaveSlideContext;
	/** The part's relationships as they are now, or undefined when the save changed none. */
	changedRelationships: () => string | undefined;
}

export interface InheritedPartInput {
	part: string;
	/** The slide's own context; everything but the relationships is shared with it. */
	slide: SaveSlideContext;
	slidePaths: readonly string[];
	readXml: (path: string) => Promise<XmlObject | undefined>;
	buildXml: (xml: XmlObject) => string;
	relationshipsNamespace: string;
}

export async function inheritedPartContext(
	input: InheritedPartInput,
): Promise<InheritedPartContext> {
	const { part, slide, slidePaths } = input;
	const data = (await input.readXml(relationshipsPartFor(part))) ?? {};
	const root = (data['Relationships'] || {}) as XmlObject;
	root['@_xmlns'] ??= input.relationshipsNamespace;
	const entries = root['Relationship'];
	const relationships = (
		Array.isArray(entries) ? entries : entries ? [entries] : []
	) as XmlObject[];
	root['Relationship'] = relationships;
	data['Relationships'] = root;
	const registry = new PptxSlideRelationshipRegistry({ relationships });
	const before = input.buildXml(data);
	return {
		context: {
			...slide,
			slide: { id: part, rId: '', slideNumber: 0, elements: slide.slide.elements },
			hostSlideId: slide.slide.id,
			slideRelationships: relationships,
			slideRelationshipRegistry: registry,
			resolveHyperlinkRelationshipId: (target, forceExternal) =>
				registry.resolveHyperlinkRelationshipId(target, forceExternal),
			getSlideRelationshipMap: () => registry.toRelationshipMap(),
			slideTargetAt: (index) => {
				const target = slidePaths[index];
				return target ? relativePartTarget(part, target) : undefined;
			},
		},
		changedRelationships: () => {
			const after = input.buildXml(data);
			return after === before ? undefined : after;
		},
	};
}

/**
 * Renumber what `shape`, not in `spTree` yet, shares with a shape already there; the latter stays.
 * Returns the ids that changed.
 */
export function giveFreeShapeIds(shape: XmlObject, spTree: XmlObject): Map<string, string> {
	const present = shapeTreeIds(spTree).all;
	const taken = new Set<string>([...present, ...shapeTreeIds({ 'p:added': shape }).all]);
	let next = 1;
	for (const id of taken) {
		const value = parseShapeId(id);
		if (value !== undefined && value < MAX_SHAPE_ID) next = Math.max(next, value + 1);
	}
	const renamed = new Map<string, string>();
	visitXmlObjects(shape, (node, tag) => {
		const id = String(node['@_id'] ?? '');
		if (!tag.endsWith(':cNvPr') || !present.has(id)) return;
		while (taken.has(String(next))) next = next >= MAX_SHAPE_ID ? 1 : next + 1;
		taken.add(String(next));
		renamed.set(id, String(next));
		node['@_id'] = String(next);
	});
	remapShapeIdReferences(shape, renamed);
	return renamed;
}
