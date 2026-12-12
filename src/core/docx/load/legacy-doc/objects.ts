import {
	ENTRY_TYPE_STORAGE,
	ENTRY_TYPE_STREAM,
	type Ole2DirectoryEntry,
	type Ole2File,
} from '@christophervr/ole2/ole2-parser-types';
import { buildCompoundFile, type CompoundFileNode } from '@christophervr/ole2/ole2-tree-write';
import type { DocOleObject } from '@christophervr/ole2/doc-objects-types';
import { RELATIONSHIP_TYPES } from '../../../opc/index';
import { officePackageDrawing } from '../../write-drawing-payload';
import { buildXml, parseXml } from '../../xml';
import type { Conversion } from './context';

const MAX_BYTES = 64 * 1024 * 1024;
const MAX_ENTRIES = 8192;

/** Only copy the referenced ObjectPool subtree. ole2 owns the directory, stream reads
 * and CFB serialization. Never open an embedded file or follow a linked object. */
export class EmbeddedObjects {
	readonly files = new Map<string, Uint8Array>();
	readonly #entries = new Map<string, Ole2DirectoryEntry[]>();
	readonly #seen = new Set<string>();
	readonly #parts = new Map<string, string>();
	#remaining = MAX_BYTES;

	constructor(private readonly file: Ole2File) {
		for (const entry of file.entries) {
			const path = entry.path;
			if (path?.[0]?.toLowerCase() !== 'objectpool' || !path[1]) continue;
			const key = path[1].toLowerCase();
			const group = this.#entries.get(key) ?? [];
			group.push(entry);
			this.#entries.set(key, group);
		}
	}

	add(object: DocOleObject): string | undefined {
		const key = object.storageName.toLowerCase();
		if (object.linked || !object.progId) return undefined;
		if (this.#seen.has(key)) return this.#parts.get(key);
		this.#seen.add(key);
		const entries = this.#entries.get(key);
		if (!entries || entries.length > MAX_ENTRIES) return undefined;
		const roots = entries.filter((entry) => entry.path?.length === 2);
		const root = roots[0];
		if (roots.length !== 1 || root?.type !== ENTRY_TYPE_STORAGE) return undefined;
		try {
			const nodes: CompoundFileNode[] = [];
			let total = 0;
			for (const entry of entries) {
				if (entry === root) continue;
				if (!entry.path || entry.path.length > 64) return undefined;
				const node: CompoundFileNode = {
					path: entry.path.slice(2),
					clsid: entry.clsid,
					stateBits: entry.stateBits,
				};
				if (entry.createdFileTime !== undefined) node.createdFileTime = entry.createdFileTime;
				if (entry.modifiedFileTime !== undefined) node.modifiedFileTime = entry.modifiedFileTime;
				if (entry.type === ENTRY_TYPE_STREAM) {
					total += entry.size;
					if (total > this.#remaining) return undefined;
					const data = this.file.getStreamById(entry.id);
					if (!data || data.length !== entry.size) return undefined;
					node.data = data;
				} else if (entry.type !== ENTRY_TYPE_STORAGE) return undefined;
				nodes.push(node);
			}
			if (!total) return undefined;
			const bytes = buildCompoundFile(nodes, {
				rootClsid: root.clsid,
				rootStateBits: root.stateBits,
				...(root.modifiedFileTime !== undefined
					? { rootModifiedFileTime: root.modifiedFileTime }
					: {}),
			});
			if (bytes.length > this.#remaining) return undefined;
			this.#remaining -= bytes.length;
			const path = `embeddings/oleObject${this.files.size + 1}.bin`;
			this.files.set(path, bytes);
			this.#parts.set(key, path);
			return path;
		} catch {
			return undefined;
		}
	}
}

export function embeddedObjectXml(
	conversion: Conversion,
	object: DocOleObject,
): string | undefined {
	const part = conversion.objects?.add(object);
	if (!part || !object.progId) return undefined;
	const id = conversion.rels.add(RELATIONSHIP_TYPES.oleObject, part);
	const preview = object.preview;
	const image = preview?.blip && conversion.imageRelationship(preview.blip);
	const frame = {
		widthPx: preview && preview.widthTwips > 0 ? preview.widthTwips / 15 : 96,
		heightPx: preview && preview.heightTwips > 0 ? preview.heightTwips / 15 : 96,
		title: preview?.alt || preview?.name || object.progId,
	};
	if (!image) conversion.warn('An embedded object was kept without a displayable preview.');
	return buildXml(
		officePackageDrawing(
			parseXml('<root/>'),
			frame,
			object.progId,
			id,
			image,
			String(conversion.nextDocPrId()),
			'Content',
		),
	);
}
