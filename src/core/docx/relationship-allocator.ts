// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Assigns fresh relationship ids when write.ts introduces a new external hyperlink or a
// newly inserted picture, and records what save.ts must add to word/_rels/document.xml.rels.
import { RELATIONSHIP_TYPES, isSafeHyperlinkHref, nextRelationshipId } from '../opc/index';
import type { ChartExSpace, ChartSpace } from '../chart/index';
import type { DocxDiagram } from './diagram';
import type { BlockCopies } from './block-copies';
import { INK_RELATIONSHIP, type DocxInk } from './ink';
import { DocPrIdAllocator } from './docpr-ids';
import { isWordNavigableHref } from './hyperlink';
import { isElement, REL_NS, type XmlDocument } from './xml';

export const HYPERLINK_RELATIONSHIP_TYPE = RELATIONSHIP_TYPES.hyperlink;
export const IMAGE_RELATIONSHIP_TYPE = RELATIONSHIP_TYPES.image;
export const CHART_RELATIONSHIP_TYPE =
	'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart';
export const CHART_EX_RELATIONSHIP_TYPE =
	'http://schemas.microsoft.com/office/2014/relationships/chartEx';
export { isSafeHyperlinkHref };

export interface NewRelationship {
	id: string;
	type: string;
	target: string;
	mode: 'Internal' | 'External';
	/** Absolute package part name (e.g. `word/media/image1.png`), set only for newly added media parts. */
	partName?: string;
	/** A new XML part: its content type goes into an `Override`, not an extension `Default`. */
	overrideContentType?: string;
	/** The new part's text, when the writer produced it (otherwise it comes from pending media). */
	content?: string;
	/** A chart inserted in this session: its part, relationships and workbook are created on save, which sets the target. */
	chart?: ChartSpace;
	/** An extended chart inserted in this session, written the same way as {@link chart}. */
	chartEx?: ChartExSpace;
	/** Ink drawn in this session: its InkML part (`word/ink/inkN.xml`) is written and named on save. */
	ink?: DocxInk;
	/** A diagram inserted in this session: its data part is written with the relationships. */
	diagramData?: DocxDiagram;
}

/** The parts of a declared relationship that say what it points at. */
export interface RelationshipTarget {
	readonly type: string;
	readonly target: string;
	readonly mode?: string;
}

/** What a relationship points at, as one string: equal for two ids to the same target. */
export function describeRelationship(relationship: RelationshipTarget): string {
	return JSON.stringify([relationship.type, relationship.mode ?? 'Internal', relationship.target]);
}

/** A resolver over the relationships a part declares (see `storyKey`). */
export function relationshipResolver(
	relationships: ReadonlyMap<string, RelationshipTarget>,
): (id: string) => string | undefined {
	return (id) => {
		const relationship = relationships.get(id);
		return relationship && describeRelationship(relationship);
	};
}

/**
 * A part a new diagram adds: its relationship type and its text, or for the data part the
 * diagram, whose data the relationships writer serialises (loading that writer only then).
 */
export interface NewDiagramPart {
	partName: string;
	type: string;
	contentType: string;
	content?: string;
	diagramData?: DocxDiagram;
}

/** Walks every element/attribute in a parsed document.xml to find relationship ids already in use. */
export function scanUsedRelationshipIds(doc: XmlDocument): Set<string> {
	const used = new Set<string>();
	// Iterative and allocation-free: this runs over the whole body on every save.
	const stack: Node[] = doc.documentElement ? [doc.documentElement] : [];
	while (stack.length) {
		const node = stack.pop()!;
		if (!isElement(node)) continue;
		const attributes = node.attributes;
		for (let index = 0; index < attributes.length; index++) {
			const attribute = attributes.item(index);
			if (attribute?.namespaceURI === REL_NS) used.add(attribute.value);
		}
		for (let child = node.firstChild; child; child = child.nextSibling) stack.push(child);
	}
	return used;
}

/** Allocates unused `rIdN` ids for new relationships introduced while applying a model diff. */
export class RelationshipAllocator {
	/** Nested text boxes write into the same part and use the same merge source ids. */
	blockCopies?: BlockCopies;
	private readonly used: Set<string>;
	private readonly created: NewRelationship[] = [];
	private readonly binaryPartIds = new Map<string, string>();

	/** Shared drawing-id allocator, so `wp:docPr` ids stay unique across every part of a save. */
	readonly docPrIds: DocPrIdAllocator;

	/** The ink parts this part's relationships name, by relationship id. */
	readonly inkParts = new Map<string, string>();

	/** The relationships the part's .rels already declares, by id (see {@link describe}). */
	private declared: ReadonlyMap<string, RelationshipTarget> = new Map();

	constructor(existingIds: Iterable<string>, docPrIds: DocPrIdAllocator = new DocPrIdAllocator()) {
		this.used = new Set(existingIds);
		this.docPrIds = docPrIds;
	}

	/** Records the relationships the part already declares, so {@link describe} can name them. */
	declare(relationships: ReadonlyMap<string, RelationshipTarget>): this {
		this.declared = relationships;
		return this;
	}

	/**
	 * What relationship `id` points at (type, mode and target), for a relationship the part
	 * declares or one this save added; `undefined` for an id the part does not know. Two ids with
	 * the same description are interchangeable in the part.
	 */
	readonly describe = (id: string): string | undefined => {
		const relationship = this.declared.get(id) ?? this.created.find((item) => item.id === id);
		return relationship && describeRelationship(relationship);
	};

	private nextId(): string {
		const id = nextRelationshipId(this.used);
		this.used.add(id);
		return id;
	}

	/** Registers a brand-new external hyperlink target and returns its relationship id. */
	addExternalHyperlink(href: string): string {
		if (!isWordNavigableHref(href))
			throw new Error(
				`Unsupported hyperlink target: only http(s), mailto, tel and ftp links are supported.`,
			);
		const id = this.nextId();
		this.created.push({ id, type: HYPERLINK_RELATIONSHIP_TYPE, target: href, mode: 'External' });
		return id;
	}

	/** Registers (once per part) a newly inserted image part and returns its relationship id. */
	addImage(partName: string): string {
		return this.addBinaryPart(IMAGE_RELATIONSHIP_TYPE, partName);
	}

	addBinaryPart(type: string, partName: string): string {
		const key = `${type}:${partName}`;
		const existing = this.binaryPartIds.get(key);
		if (existing) return existing;
		const id = this.nextId();
		this.created.push({
			id,
			type,
			target: partName.replace(/^word\//, ''),
			mode: 'Internal',
			partName,
		});
		this.binaryPartIds.set(key, id);
		return id;
	}

	/**
	 * Registers (once) a relationship as written elsewhere: to a part the saved package will hold
	 * (`partName`) or to an external `target`. The part's bytes are the caller's to add.
	 */
	addRelationship(type: string, relationship: { partName?: string; target?: string }): string {
		const { partName, target } = relationship;
		const key = `${type}:${partName ?? ''}:${target ?? ''}`;
		const existing = this.binaryPartIds.get(key);
		if (existing) return existing;
		const id = this.nextId();
		this.created.push(
			partName
				? {
						id,
						type,
						target: partName.startsWith('word/') ? partName.slice(5) : `/${partName}`,
						mode: 'Internal',
					}
				: { id, type, target: target ?? '', mode: 'External' },
		);
		this.binaryPartIds.set(key, id);
		return id;
	}

	/** Registers the relationships of a carried drawing, whose parts name some of them by their ids. */
	addCarried(relationships: Readonly<Record<string, { type: string; partName: string }>>): void {
		for (const [id, { type, partName }] of Object.entries(relationships)) {
			if (this.used.has(id)) continue;
			this.used.add(id);
			this.created.push({
				...{ id, type, mode: 'Internal' },
				target: partName.replace(/^word\//, ''),
			});
		}
	}

	/** Registers a part of a newly inserted diagram and returns its relationship id. */
	addDiagramPart(part: NewDiagramPart): string {
		const id = this.nextId();
		this.created.push({
			id,
			type: part.type,
			target: part.partName.replace(/^word\//, ''),
			mode: 'Internal',
			partName: part.partName,
			overrideContentType: part.contentType,
			...(part.content !== undefined ? { content: part.content } : {}),
			...(part.diagramData ? { diagramData: part.diagramData } : {}),
		});
		return id;
	}

	/** Registers a chart inserted in this session; its part is named when the relationships are written. */
	addChart(space: ChartSpace): string {
		const id = this.nextId();
		this.created.push({
			id,
			type: CHART_RELATIONSHIP_TYPE,
			target: '',
			mode: 'Internal',
			chart: space,
		});
		return id;
	}

	/** Registers an extended chart inserted in this session; its part is named on write. */
	addChartEx(space: ChartExSpace): string {
		const id = this.nextId();
		this.created.push({
			id,
			type: CHART_EX_RELATIONSHIP_TYPE,
			target: '',
			mode: 'Internal',
			chartEx: space,
		});
		return id;
	}

	/** Registers ink drawn in this session; its InkML part is named and written on save. */
	addInk(ink: DocxInk): string {
		const id = this.nextId();
		this.created.push({
			id,
			type: INK_RELATIONSHIP,
			target: '',
			mode: 'Internal',
			ink,
		});
		return id;
	}

	get newRelationships(): readonly NewRelationship[] {
		return this.created;
	}
}
