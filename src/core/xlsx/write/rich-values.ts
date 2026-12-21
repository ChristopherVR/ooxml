import { relativePartTarget } from '../../opc/clone-part-graph';
import { RELATIONSHIP_TYPES } from '../../opc/relationship-types';
import { NS } from '../../xml/namespaces';
import { buildXml, children, first, parseXml, type XmlElement } from '../../xml/xml';
import type { SourceIndex } from '../read/package';
import { richPartName } from '../read/rich-values';
import {
	LOCAL_IMAGE_KEY,
	RICH_ERRORS,
	RICH_PARTS,
	SPILL_RICH_ERROR,
	richError,
	richIndex,
	type EmbeddedCellPicture,
	type RichValueStore,
} from '../rich-values';
import type { ErrorCode } from '../model';
import type { MetadataPlan } from './metadata';
import { type PackageWriter, RelationshipSet } from './package-writer';
import { encodeEscapes } from './xml-out';

type Part = (typeof RICH_PARTS)[keyof typeof RICH_PARTS];
type WritePart = (part: Part, existing: string | undefined, root: XmlElement) => string;
type NewValue =
	| { readonly kind: 'picture'; readonly picture: EmbeddedCellPicture }
	| { readonly kind: 'error'; readonly id: string };

function append(root: XmlElement, local: string, before: XmlElement | null = null): XmlElement {
	const node = root.ownerDocument.createElementNS(root.namespaceURI, local);
	root.insertBefore(node, before);
	return node;
}

/** Appends new rich values, keeping every pre-existing rich-value and metadata index. */
export class RichValueWritePlan {
	private readonly pending = new Map<string, { value: NewValue; vm: number }>();
	private readonly dataPart: string | undefined;
	private data: XmlElement | undefined;
	private structuresRoot: XmlElement | undefined;
	private recordOffset = 0;
	/** Set when new values cannot be appended safely; every `add` then answers `undefined`. */
	private blocked = false;

	constructor(
		private readonly writer: PackageWriter,
		private readonly source: SourceIndex | undefined,
		private readonly book: string,
		private readonly metadataPart: string | undefined,
		private readonly metadata: MetadataPlan,
		private readonly reserved: ReadonlySet<string>,
		private readonly store?: RichValueStore,
	) {
		this.dataPart = this.name(RICH_PARTS.data);
	}

	private name(part: Part): string | undefined {
		return richPartName(this.source, this.book, this.metadataPart, part);
	}

	private root(part: Part, name: string | undefined): XmlElement {
		const xml = name && this.source?.text(name);
		if (name && !xml) throw new Error('Cannot read the source rich-data part.');
		const root = parseXml(xml || `<${part.root} xmlns="${part.ns}"/>`, {
			label: 'XLSX rich data',
			limits: { maxNodes: 250_000, maxDepth: 64 },
		}).documentElement;
		if (root.localName !== part.root || root.namespaceURI !== part.ns)
			throw new Error('Cannot add a picture to a malformed rich-data part.');
		return root;
	}

	/**
	 * Whether a source `vm` on a cell holding `code` may be written back: the source
	 * metadata must still have that block, and a block that names a rich error must name this one (a
	 * cell whose result changed would otherwise reload as the old error).
	 */
	keepsVm(vm: number, code: ErrorCode): boolean {
		if (!this.metadata.keepsVm(vm)) return false;
		const stored = richError(this.store, vm);
		return stored === undefined ? !RICH_ERRORS.has(code) : stored === code;
	}

	/**
	 * Opens the source rich-data parts the first time a value is added. A part that cannot be
	 * parsed within the limits, a data part without its structure part (its records name structures
	 * by index), or kept metadata that points past the records (a new record would take the index)
	 * block appending: the cell then keeps its plain error and the parts are carried as they were.
	 */
	private open(): boolean {
		if (this.data) return true;
		if (this.blocked) return false;
		try {
			const data = this.root(RICH_PARTS.data, this.dataPart);
			const structureName = this.name(RICH_PARTS.structures);
			const records = children(data, 'rv', RICH_PARTS.data.ns);
			if (!this.metadata.canAppendRich(records.length))
				throw new Error('Metadata past the records.');
			this.structuresRoot = this.root(RICH_PARTS.structures, structureName);
			const count = children(this.structuresRoot, 's', RICH_PARTS.structures.ns).length;
			for (const record of records) {
				const index = richIndex(record.getAttribute('s') ?? undefined);
				if (index === undefined || index >= count) throw new Error('Missing rich-value structure.');
			}
			this.data = data;
			this.recordOffset = records.length;
			return true;
		} catch {
			this.blocked = true;
			return false;
		}
	}

	add(value: NewValue): number | undefined {
		const key = JSON.stringify(value);
		const existing = this.pending.get(key);
		if (existing) return existing.vm;
		if (!this.open()) return undefined;
		const vm = this.metadata.addRichValue(this.recordOffset + this.pending.size);
		this.pending.set(key, { value, vm });
		return vm;
	}

	write(bookRels: RelationshipSet): void {
		if (!this.data) return;
		const write: WritePart = (part, existing, root) => {
			const name =
				existing ??
				this.writer.uniqueName(
					(n) => `xl/richData/${n === 1 ? part.file : part.file.replace('.xml', `${n}.xml`)}`,
					this.reserved,
				);
			if (existing) this.writer.carry(existing);
			this.writer.add(name, buildXml(root.ownerDocument), part.type);
			if (!existing) bookRels.add(part.rel, relativePartTarget(this.book, name));
			return name;
		};
		const structureName = this.name(RICH_PARTS.structures);
		const structures = this.structuresRoot ?? this.root(RICH_PARTS.structures, structureName);
		const entries = children(structures, 's', RICH_PARTS.structures.ns);
		const oldStructureCount = entries.length;
		const values = [...this.pending.values()].map(({ value }) => value);
		const pictures = values.flatMap((value) => (value.kind === 'picture' ? [value.picture] : []));
		const images = pictures.length
			? this.writeImageRelations(pictures, write)
			: new Map<string, number>();
		const imageStructure = pictures.length
			? ensureStructure(structures, entries, '_localImage', [
					[LOCAL_IMAGE_KEY, 'i'],
					['CalcOrigin', 'i'],
					['Text', 's'],
				])
			: -1;
		const isSpill = (value: NewValue) => value.kind === 'error' && value.id === SPILL_RICH_ERROR;
		const errorStructure = values.some((value) => value.kind === 'error' && !isSpill(value))
			? ensureStructure(structures, entries, '_error', [['errorType', 'i']])
			: -1;
		// A spill error carries the extra columns and rows of the blocked result ([MS-XLSX]
		// 2.3.6.1.3); the model does not keep a blocked spill's size, so both are written as 0.
		const spillStructure = values.some(isSpill)
			? ensureStructure(structures, entries, '_error', [
					['colOffset', 'i'],
					['errorType', 'i'],
					['rwOffset', 'i'],
				])
			: -1;
		if (entries.length !== oldStructureCount) {
			structures.setAttribute('count', String(entries.length));
			write(RICH_PARTS.structures, structureName, structures);
		}
		const dataExt = first(this.data, 'extLst', RICH_PARTS.data.ns) ?? null;
		for (const value of values) {
			const record = append(this.data, 'rv', dataExt);
			const structure =
				value.kind === 'picture'
					? imageStructure
					: isSpill(value)
						? spillStructure
						: errorStructure;
			record.setAttribute('s', String(structure));
			const fields =
				value.kind === 'picture'
					? [String(images.get(value.picture.partName)), '5', encodeEscapes(value.picture.altText)]
					: isSpill(value)
						? ['0', value.id, '0']
						: [value.id];
			for (const field of fields) append(record, 'v').textContent = field;
		}
		this.data.setAttribute('count', String(this.recordOffset + values.length));
		write(RICH_PARTS.data, this.dataPart, this.data);
		if (!this.name(RICH_PARTS.types))
			write(RICH_PARTS.types, undefined, this.root(RICH_PARTS.types, undefined));
	}

	private writeImageRelations(
		pictures: readonly EmbeddedCellPicture[],
		write: WritePart,
	): Map<string, number> {
		const relPart = RICH_PARTS.relationships;
		const oldRelName = this.name(relPart);
		const relRoot = this.root(relPart, oldRelName);
		const relName =
			oldRelName ??
			this.writer.uniqueName(
				(n) => `xl/richData/${n === 1 ? relPart.file : `richValueRel${n}.xml`}`,
				this.reserved,
			);
		const rels = new RelationshipSet();
		if (oldRelName && this.source)
			for (const [id, rel] of this.source.rels(oldRelName)) rels.keep(id, rel);
		const images = new Map<string, number>();
		const existingRels = children(relRoot, 'rel', relPart.ns);
		existingRels.forEach((rel, index) => {
			const relation = oldRelName
				? this.source?.rels(oldRelName).get(rel.getAttributeNS(NS.r, 'id') ?? '')
				: undefined;
			if (oldRelName && relation?.type === RELATIONSHIP_TYPES.image) {
				const target = this.source?.target(oldRelName, relation);
				if (target) images.set(target, index);
			}
		});
		let relationIndex = existingRels.length;
		const relExt = first(relRoot, 'extLst', relPart.ns) ?? null;
		for (const { partName } of pictures) {
			if (images.has(partName)) continue;
			images.set(partName, relationIndex++);
			this.writer.carry(partName);
			const id = rels.add(RELATIONSHIP_TYPES.image, relativePartTarget(relName, partName));
			append(relRoot, 'rel', relExt).setAttributeNS(NS.r, 'r:id', id);
		}
		if (relationIndex !== existingRels.length) {
			write(relPart, oldRelName, relRoot);
			this.writer.rels(relName, rels);
		}
		return images;
	}
}

function ensureStructure(
	root: XmlElement,
	entries: XmlElement[],
	type: string,
	keys: ReadonlyArray<readonly [string, string]>,
): number {
	const existing = entries.findIndex((entry) => {
		if (entry.getAttribute('t') !== type) return false;
		const fields = children(entry, 'k', RICH_PARTS.structures.ns);
		return (
			fields.length === keys.length &&
			keys.every(
				([name, kind], i) =>
					fields[i]?.getAttribute('n') === name && fields[i]?.getAttribute('t') === kind,
			)
		);
	});
	if (existing >= 0) return existing;
	const entry = append(root, 's', first(root, 'extLst', RICH_PARTS.structures.ns) ?? null);
	entry.setAttribute('t', type);
	for (const [name, kind] of keys) {
		const key = append(entry, 'k');
		key.setAttribute('n', name);
		key.setAttribute('t', kind);
	}
	return entries.push(entry) - 1;
}
