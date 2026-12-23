/**
 * Save-time part ownership for slide elements.
 *
 * Every copy path (duplicate, paste, a peer's edit, an undo snapshot, an SDK clone) copies an
 * element's model, and with it the ids and paths of the package parts it shows. Two things then
 * go wrong in the package unless the save repairs them:
 *
 * - The ids belong to the part the element was read from (`relationshipSourcePath`). On another
 *   slide they name that slide's own relationships, or none.
 * - A part one element owns (a chart, a diagram, an OLE object, see `ownsRelationshipTarget`) is
 *   now claimed by two, so an edit to one silently rewrites the other, and PowerPoint refuses the
 *   file.
 *
 * {@link bindElementParts} walks the deck in order. The first element to claim an owned part keeps
 * it; every later claimant gets its own copy (fresh names, the owned parts below it copied too).
 * An element on a part other than its source gets relationships of its own on that part. Shared
 * targets (images, media, hyperlinks) stay shared. Each element then records the slide as its
 * source, so the next save finds it at home.
 *
 * @module core/core/runtime/element-part-binding
 */
import type JSZip from 'jszip';
import { withDiagramDrawingRelationship } from '../../../../diagram/write/cache';
import { clonePart, relativePartTarget } from '../../../../opc/clone-part-graph';
import { olePartPath } from './save-shape-xml-ole';
import { ownsRelationshipTarget } from '../../../../opc/part-ownership';
import { RELATIONSHIP_TYPES } from '../../../../opc/relationship-types';
import {
	buildRelationshipsXml,
	nextRelationshipId,
	parseRelationships,
	relationshipsPartFor,
	resolvePartPath,
	type Relationship,
} from '../../../../opc/relationships';
import type { PptxElement } from '../../types';
import { cloneElement } from '../../utils/clone-utils';
import { isTemplateElementId } from '../../utils/group-ops';
import { remapPartPaths } from '../builders/duplicate-slide-parts';
import {
	elementRelationshipIds,
	envelopeIds,
	renameElementRelationshipIds,
	type EnvelopeCopies,
} from './element-relationship-ids';
import { alternateContentBlocks, packageSaveCopy } from './package-save-copy';
import {
	chartRelationship,
	embeddedImagePath,
	localAssetRelationship,
	sharedChartId,
} from './element-source-parts';

/** A slide part, as opposed to a layout, master or other template part. */
const SLIDE_PART = /^ppt\/slides\/[^/]+\.xml$/u;

/** Relationships of one part, keyed by id. */
export type PartRelationships = Map<string, Relationship>;

interface SourcePartRelationships {
	entry: JSZip.JSZipObject | null;
	relationships: PartRelationships;
}

export type ElementSourceRelationships = ReadonlyMap<string, SourcePartRelationships>;

/** Slides and editable template parts both own a shape tree and a relationship table. */
export interface ElementPart {
	readonly id: string;
	readonly elements: readonly PptxElement[];
	readonly template?: true;
	/** Shapes of the template that a slide shows: their ids carry the `layout-` / `master-` prefix. */
	readonly inherited?: true;
}

export interface ElementPartBindingInput {
	zip: JSZip;
	imageRelationshipType?: string;
	slides: readonly ElementPart[];
	/**
	 * Relationships of the elements' source parts as they were before this save changed the
	 * package (a slide deleted this save has lost its own). Other parts are read from the package.
	 */
	sourceRelationships: ElementSourceRelationships;
	/** Which relationships of a copied part lead to parts the copy needs its own of. */
	shouldClone: (relationship: Relationship) => boolean;
	/**
	 * Moves session state keyed by part path (chart baselines, revisions) onto the copies, whose
	 * element now names them by the renamed relationship ids. A chart part that only has another id
	 * is listed as its own copy.
	 */
	onPartsCopied: (
		copies: ReadonlyMap<string, string>,
		renames: ReadonlyMap<string, string>,
	) => void;
	/** Reports the part that prevented saving an independent copy. */
	onCopyFailed: (element: PptxElement, part: string, error: unknown) => void;
	/** Keep the original room model independent of this archive's allocations. */
	onBound?: (slide: string, element: PptxElement, binding: Binding) => void;
}

/**
 * Every element on a slide, group members included, in paint order. Layout and master elements
 * shown on the slide (`layout-` / `master-` ids) are saved into their own part and are skipped,
 * unless the list is one of that part's own (`inherited`).
 */
function collectElements(
	elements: readonly PptxElement[],
	out: PptxElement[],
	inherited = false,
): void {
	for (let i = 0; i < elements.length; i++) {
		const element = elements[i]!;
		if (!inherited && isTemplateElementId(element.id)) continue;
		out.push(element);
		if (element.type === 'group') collectElements(element.children, out, inherited);
	}
}

function borrowed(element: PptxElement, part: string): boolean {
	if (isTemplateElementId(element.id)) return false;
	if (element.relationshipSourcePath && element.relationshipSourcePath !== part) return true;
	return element.type === 'group' && element.children.some((child) => borrowed(child, part));
}

/** Even a shallow paste can share the source's entire array, nested groups or raw shape. */
export function detachBorrowedElements(elements: PptxElement[], part: string): PptxElement[] {
	if (!elements.some((element) => borrowed(element, part))) return elements;
	return elements.map((element) => (borrowed(element, part) ? packageSaveCopy(element) : element));
}

/** See {@link ElementPartBindingInput.sourceRelationships}; read before slides are reconciled. */
export async function readElementSourceRelationships(
	zip: JSZip,
	slides: readonly ElementPart[],
	baseRelationships?: ReadonlyMap<string, JSZip.JSZipObject>,
	/** Tables of sources that are no parts: those of elements that came from another file. */
	carriers?: ReadonlyMap<string, PartRelationships>,
): Promise<ElementSourceRelationships> {
	const needed = new Set<string>();
	const scratch: PptxElement[] = [];
	for (let s = 0; s < slides.length; s++) {
		const slide = slides[s]!;
		scratch.length = 0;
		collectElements(slide.elements, scratch, slide.inherited);
		for (let i = 0; i < scratch.length; i++) {
			const element = scratch[i]!;
			const source = element.relationshipSourcePath;
			if (source) needed.add(source);
		}
	}
	const result = new Map<string, SourcePartRelationships>();
	if (needed.size === 0) return result;
	const sources = Array.from(needed);
	const loaded = await Promise.all(
		sources.map(async (source) => {
			const carried = carriers?.get(source);
			if (carried) return [source, { entry: null, relationships: carried }] as const;
			// Never substitute a deleted slide's table for a live part's relationships.
			const entry =
				zip.file(relationshipsPartFor(source)) ??
				(!zip.file(source) ? baseRelationships?.get(source) : null) ??
				null;
			const relationships = parseRelationships(await entry?.async('string'));
			return [source, { entry, relationships }] as const;
		}),
	);
	for (let i = 0; i < loaded.length; i++) {
		const pair = loaded[i]!;
		result.set(pair[0], pair[1]);
	}
	return result;
}

/**
 * The id of a relationship of `part` to `target` (a part path, or an address when external),
 * adding one when there is none.
 */
function relationshipTo(
	relationships: PartRelationships,
	part: string,
	{ type, mode }: Relationship,
	target: string,
): string {
	const internal = mode !== 'External';
	for (const relationship of relationships.values()) {
		const at = internal ? resolvePartPath(part, relationship.target) : relationship.target;
		if (relationship.type === type && relationship.mode === mode && at === target)
			return relationship.id;
	}
	const id = nextRelationshipId(new Set(relationships.keys()));
	relationships.set(id, {
		id,
		type,
		mode,
		target: internal ? relativePartTarget(part, target) : target,
	});
	return id;
}

export interface Binding {
	renames: Map<string, string>;
	copies: Map<string, string>;
	/** Relative targets cached in the element in addition to relationship ids. */
	targets?: Map<string, { before: string; after: string }>;
}

/** Reapply the local allocation without copying any more parts or changing the archive. */
export function applyPartBinding(
	element: PptxElement,
	slidePath: string,
	source: string,
	{ renames, copies, targets }: Binding,
	envelopes?: EnvelopeCopies,
): void {
	// Children are individual claimants in the work list. Keep their identities and let each
	// child remap its own paths, even when the group itself has a picture fill or hyperlink.
	const own = element.type === 'group' ? { ...element, children: [] } : element;
	const copy = cloneElement(own);
	for (const action of [copy.actionClick, copy.actionHover]) {
		if (!action) continue;
		const url = action.rId ? targets?.get(action.rId) : undefined;
		if (url && action.url === url.before) action.url = url.after;
		const sound = action.soundRId ? targets?.get(action.soundRId) : undefined;
		if (sound && action.soundPath === sound.before) action.soundPath = sound.after;
	}
	renameElementRelationshipIds(copy, renames, envelopes);
	remapPartPaths(copy, copies);
	if (copy.type === 'group' && element.type === 'group') copy.children = element.children;
	Object.assign(element, copy);
	if (element.type === 'ole' && element.oleTarget && !element.isLinked) {
		const part = olePartPath(source, element.oleTarget);
		element.oleTarget = relativePartTarget(slidePath, copies.get(part) ?? part);
	}
	element.relationshipSourcePath = slidePath;
}

async function retargetElement(
	zip: JSZip,
	element: PptxElement,
	slidePath: string,
	source: string,
	binding: Binding,
	relationships: PartRelationships,
	envelopes: EnvelopeCopies,
): Promise<void> {
	const drawingId = element.type === 'smartArt' ? element.smartArtData?.drawingRelId : undefined;
	const { renames } = binding;
	applyPartBinding(element, slidePath, source, binding, envelopes);
	// A diagram's data part names its drawing by the host slide's relationship id.
	const data = element.type === 'smartArt' ? element.smartArtData : undefined;
	if (!drawingId || !renames.has(drawingId) || !data?.dataRelId || !data.drawingRelId) return;
	const dataRelationship = relationships.get(data.dataRelId);
	if (!dataRelationship) return;
	const dataPart = resolvePartPath(slidePath, dataRelationship.target);
	const xml = await zip.file(dataPart)?.async('string');
	if (xml) zip.file(dataPart, withDiagramDrawingRelationship(xml, data.drawingRelId));
}

/** See the module comment. Changes slide relationships and elements in place. */
export async function bindElementParts(input: ElementPartBindingInput): Promise<void> {
	const { zip } = input;
	const slidePaths = new Set(input.slides.filter((part) => !part.template).map((part) => part.id));
	const owners = new Map<string, PptxElement>();
	const readRelationships = async (part: string): Promise<PartRelationships> =>
		input.sourceRelationships.get(part)?.relationships ??
		parseRelationships(await zip.file(relationshipsPartFor(part))?.async('string'));

	/** An element can cite a part both directly and through another owned part's graph. */
	const copyOwnedPart = async (
		element: PptxElement,
		part: string,
		copies: Map<string, string>,
	): Promise<string> => {
		const existing = copies.get(part);
		if (existing) return existing;
		try {
			const copied = await clonePart({
				zip,
				part,
				copies: new Map(copies),
				shouldClone: input.shouldClone,
			});
			for (const [from, to] of copied) copies.set(from, to);
			return copied.get(part) ?? part;
		} catch (error) {
			input.onCopyFailed(element, part, error);
			// Sharing an owned part would redirect edits to the original and can prevent opening.
			throw error;
		}
	};

	const scratch: PptxElement[] = [];
	for (const slide of input.slides) {
		scratch.length = 0;
		collectElements(slide.elements, scratch, slide.inherited);
		const envelopes: EnvelopeCopies = new Map();
		const alternateIds = new WeakMap<object, ReadonlySet<string>>();
		const reused = new WeakMap<object, Map<string, string>>();
		let relationships: PartRelationships | undefined;
		const relsPath = relationshipsPartFor(slide.id);
		const ensureSlideRelationships = async (): Promise<PartRelationships> => {
			if (relationships) return relationships;
			const relsEntry = zip.file(relsPath);
			const sourcePart = input.sourceRelationships.get(slide.id);
			// Reconciliation can replace the entry. Keep the source snapshot for moved elements
			// and use a separate map of current relationships for the receiving slide.
			relationships =
				sourcePart?.entry === relsEntry
					? new Map(sourcePart.relationships)
					: parseRelationships(await relsEntry?.async('string'));
			return relationships;
		};
		let changed = false;
		for (let i = 0; i < scratch.length; i++) {
			const element = scratch[i]!;
			const source = element.relationshipSourcePath ?? slide.id;
			const resolveSource = !!input.onBound || source !== slide.id;
			const trackedChart = resolveSource && sharedChartId(element);
			const ids = elementRelationshipIds(element);
			if (ids.size === 0) continue;
			const slideRels = await ensureSlideRelationships();
			// The other template can be absent from the save options. Its original bytes and
			// all parts they reference still belong to it, even without an in-memory claimant.
			// A slide deleted this save keeps nothing: what moves off it keeps its parts.
			// An inherited shape is listed only when it is a copy, also one made on the same part.
			const crossesTemplate =
				slide.inherited ||
				(source !== slide.id &&
					(slide.template || (!slidePaths.has(source) && !SLIDE_PART.test(source))));
			const declared = source === slide.id ? slideRels : await readRelationships(source);
			const binding: Binding = { renames: new Map(), copies: new Map() };
			const envelope = element.rawXml && alternateContentBlocks.get(element.rawXml);
			let shared: Map<string, string> | undefined;
			let hidden: ReadonlySet<string> | undefined;
			if (envelope && envelope.childRefs.length > 1) {
				hidden = alternateIds.get(envelope) ?? envelopeIds(envelope);
				alternateIds.set(envelope, hidden);
				shared = reused.get(envelope) ?? new Map<string, string>();
				reused.set(envelope, shared);
			}
			for (const id of ids) {
				const prior = shared?.get(id);
				if (prior) {
					if (prior !== id) binding.renames.set(id, prior);
					continue;
				}
				const relationship =
					id === trackedChart
						? chartRelationship(zip, element, source, declared, id)
						: resolveSource || (element.type === 'ole' && element.oleContentDirty)
							? localAssetRelationship(zip, element, source, declared, id)
							: declared.get(id);
				if (!relationship) {
					if (!resolveSource) continue;
					const target = embeddedImagePath(zip, element, id);
					if (!target && source === slide.id) continue;
					if (!target)
						throw new Error(
							`Cannot copy '${element.id}': missing relationship '${id}' on '${source}'.`,
						);
					const type = input.imageRelationshipType ?? RELATIONSHIP_TYPES.image;
					const newId = relationshipTo(
						slideRels,
						slide.id,
						{ id, type, mode: 'Internal', target },
						target,
					);
					if (hidden?.has(id)) shared?.set(id, newId);
					if (newId !== id) binding.renames.set(id, newId);
					changed = true;
					continue;
				}
				const external = relationship.mode === 'External';
				let target = external ? relationship.target : resolvePartPath(source, relationship.target);
				let moved = source !== slide.id || relationship.id !== id;
				if (!external && ownsRelationshipTarget(slide.id, relationship)) {
					const owner = owners.get(target);
					if (crossesTemplate || (owner && owner !== element)) {
						const copy = await copyOwnedPart(element, target, binding.copies);
						moved ||= copy !== target;
						target = copy;
					}
					owners.set(target, element);
				}
				if (!moved) {
					if (hidden?.has(id)) shared?.set(id, id);
					continue;
				}
				const newId = relationshipTo(slideRels, slide.id, relationship, target);
				if (hidden?.has(id)) shared?.set(id, newId);
				const local = slideRels.get(newId)!;
				if (!external && local.target !== relationship.target)
					(binding.targets ??= new Map()).set(id, {
						before: relationship.target,
						after: local.target,
					});
				if (newId !== id) binding.renames.set(id, newId);
				changed = true;
			}
			const retarget =
				binding.renames.size > 0 ||
				binding.copies.size > 0 ||
				!!binding.targets?.size ||
				!!envelope ||
				(source !== slide.id && element.type === 'ole');
			if (retarget || trackedChart || element.type === 'ole' || source !== slide.id) {
				input.onBound?.(slide.id, element, binding);
			}
			if (retarget) {
				await retargetElement(zip, element, slide.id, source, binding, slideRels, envelopes);
				const { copies, renames } = binding;
				// A chart that moved here on another id still has exactly the data of its part.
				const moved =
					copies.size === 0 && renames.size > 0 && element.type === 'chart'
						? element.chartData?.chartPartPath
						: undefined;
				if (moved !== undefined) input.onPartsCopied(new Map([[moved, moved]]), renames);
				else if (copies.size > 0) input.onPartsCopied(copies, renames);
			}
			if (element.relationshipSourcePath !== slide.id) {
				element.relationshipSourcePath = slide.id;
			}
		}
		if (changed && relationships) zip.file(relsPath, buildRelationshipsXml(relationships));
	}
}
