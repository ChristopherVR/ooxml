/**
 * The pieces a VBA package edit is planned with: its result and notice types, its error, and the
 * builder that collects the items to write and remove. See `vba-edit.ts`.
 */
import { type ContentTypes } from './content-types';
import {
	buildRelationshipsXml,
	parseRelationships,
	relationshipsPartFor,
	resolvePartPath,
	type Relationship,
	type RelationshipInput,
} from './relationships';
import { partNameKey } from './part-names';
import type { PackageNameIndex, VbaPackageReader } from './vba-part';

/** What an edit changed that the user should be told. */
export type VbaEditNoticeCode =
	| 'project-added'
	| 'project-replaced'
	| 'project-removed'
	| 'signatures-removed'
	| 'made-macro-enabled'
	| 'made-macro-free'
	| 'unreferenced-project-removed'
	| 'kept-macro-enabled-add-in'
	| 'kept-macro-enabled-macro-sheets';

export interface VbaEditNotice {
	readonly code: VbaEditNoticeCode;
	readonly message: string;
}

/** Items to write (XML as text) and to remove, applied in that order by the caller. */
export interface VbaPackageEdit {
	readonly writes: ReadonlyMap<string, Uint8Array | string>;
	readonly removes: ReadonlySet<string>;
	readonly notices: readonly VbaEditNotice[];
	/** The main content type after the edit. */
	readonly mainContentType: string;
	/** The file extension (no dot) the edited package should carry. */
	readonly extension: string;
}

export type VbaPackageErrorCode = 'not-office-package' | 'project-too-large';

export class VbaPackageError extends Error {
	override readonly name = 'VbaPackageError';
	constructor(
		readonly code: VbaPackageErrorCode,
		message: string,
	) {
		super(message);
	}
}

export interface VbaEditLimits {
	/** Largest project accepted, in bytes (default 64 MiB). */
	maxProjectBytes?: number;
}

export const DEFAULT_MAX_PROJECT_BYTES = 64 * 1024 * 1024;
export const CONTENT_TYPES_ITEM = '[Content_Types].xml';
export const EMPTY_VBA_DATA =
	'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<wne:vbaSuppData xmlns:wne="http://schemas.microsoft.com/office/word/2006/wordml"/>';

const NOTICES: Record<VbaEditNoticeCode, string> = {
	'project-added': 'A VBA project was added; the file is saved as macro-enabled.',
	'project-replaced': 'The VBA project was replaced.',
	'project-removed': 'The VBA project was removed.',
	'signatures-removed': 'The VBA project changed, so its digital signatures were removed.',
	'made-macro-enabled': 'The file type was changed to its macro-enabled form.',
	'made-macro-free': 'The file type was changed to its form without macros.',
	'unreferenced-project-removed':
		'A VBA project the document did not refer to was removed; it was never trusted to run.',
	'kept-macro-enabled-add-in': 'An add-in is always macro-enabled, so its file type was kept.',
	'kept-macro-enabled-macro-sheets':
		'The workbook still has Excel 4.0 macro sheets, so it stays macro-enabled.',
};

export const folderOf = (item: string): string => item.slice(0, item.lastIndexOf('/') + 1);

/** Relative target of `item` from the folder of `source` (both in the same or a sub folder). */
export const targetFrom = (source: string, item: string): string => {
	const folder = folderOf(source);
	return item.startsWith(folder) ? item.slice(folder.length) : `/${item}`;
};

export class PlanBuilder {
	readonly writes = new Map<string, Uint8Array | string>();
	readonly removes = new Set<string>();
	readonly notices: VbaEditNotice[] = [];
	/** Whether `[Content_Types].xml` must be rewritten. */
	typesChanged = false;
	constructor(
		readonly reader: VbaPackageReader,
		readonly index: PackageNameIndex,
		readonly types: ContentTypes,
	) {}
	notice(code: VbaEditNoticeCode): void {
		if (!this.notices.some((notice) => notice.code === code))
			this.notices.push({ code, message: NOTICES[code] });
	}
	#dropOverride(item: string): void {
		const key = partNameKey(item);
		for (const name of [...this.types.overrides.keys()])
			if (partNameKey(name) === key) {
				this.types.overrides.delete(name);
				this.typesChanged = true;
			}
	}
	setType(item: string, contentType: string): void {
		if (this.types.overrides.get(`/${item}`) === contentType) return;
		this.#dropOverride(item);
		this.types.overrides.set(`/${item}`, contentType);
		this.typesChanged = true;
	}
	/** Removes an item, its overrides and its relationships part. */
	remove(item: string): void {
		this.removes.add(item);
		this.writes.delete(item);
		this.#dropOverride(item);
		const rels = this.index.find(relationshipsPartFor(item));
		if (rels) this.removes.add(rels);
	}
	/**
	 * Rewrites the relationships of `part`, dropping those `drop` accepts (given the relationship
	 * and its resolved target) and adding `add`. An unchanged part is left as it is.
	 */
	async relink(
		part: string,
		drop: (relationship: Relationship, target: string) => boolean,
		add: RelationshipInput[] = [],
	): Promise<void> {
		const relsItem = this.index.find(relationshipsPartFor(part)) ?? relationshipsPartFor(part);
		const kept = new Map<string, RelationshipInput>();
		let changed = add.length > 0;
		for (const relationship of parseRelationships(await this.reader.text(relsItem)).values()) {
			const target =
				relationship.mode === 'Internal' ? resolvePartPath(part, relationship.target) : '';
			if (drop(relationship, target)) changed = true;
			else kept.set(relationship.id, relationship);
		}
		if (!changed) return;
		let next = 1;
		for (const relationship of add) {
			while (kept.has(`rId${next}`)) next++;
			kept.set(`rId${next}`, relationship);
		}
		if (kept.size) {
			this.removes.delete(relsItem);
			this.writes.set(relsItem, buildRelationshipsXml(kept));
		} else if (this.index.find(relsItem)) this.removes.add(relsItem);
	}
	/** A new item name in `folder` that no item still in the package takes. */
	freeName(folder: string, stem: string, extension: string): string {
		for (let n = 0; ; n++) {
			const name = `${folder}${stem}${n || ''}.${extension}`;
			const existing = this.index.find(name);
			if (!existing || this.removes.has(existing)) return name;
		}
	}
}
