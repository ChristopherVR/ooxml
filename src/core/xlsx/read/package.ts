import type JSZip from 'jszip';
// Deep imports: the OPC barrel would bring the document properties into the chunks that the
// links entry shares with the loader.
import { RELATIONSHIP_TYPES } from '../../opc/relationship-types';
import { ZipLimitError, openZip } from '../../opc/zip-limits';
import { contentTypeForPart, parseContentTypes, type ContentTypes } from '../../opc/content-types';
import {
	indexZipArchive,
	inflateZipEntry,
	type ZipArchiveEntry,
	type ZipArchiveIndex,
} from '../../opc/zip-archive';
import {
	parseRelationships,
	relationshipsPartFor,
	resolvePartPath,
	type Relationship,
} from '../../opc/relationships';
import { chartPointBudget } from '../../chart/point-limit';
import { DeferredPartMap, defersEntry } from './deferred-parts';
import { normalizeStrictMarkup } from '../../opc/strict-markup';
import { parseXml } from '../../xml/index';
import {
	type XlsxLoadLimits,
	isWorkbookTooLargeError,
	resolveLoadLimits,
	zipLimitsFor,
} from './limits';

/** Content types of the SpreadsheetML parts the reader and writer know. */
export const CONTENT_TYPES = {
	workbook: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
	workbookMacro: 'application/vnd.ms-excel.sheet.macroEnabled.main+xml',
	template: 'application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml',
	templateMacro: 'application/vnd.ms-excel.template.macroEnabled.main+xml',
	worksheet: 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
	chartsheet: 'application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml',
	sharedStrings: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml',
	styles: 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml',
	theme: 'application/vnd.openxmlformats-officedocument.theme+xml',
	comments: 'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml',
	threadedComments: 'application/vnd.ms-excel.threadedcomments+xml',
	persons: 'application/vnd.ms-excel.person+xml',
	table: 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml',
	drawing: 'application/vnd.openxmlformats-officedocument.drawing+xml',
	chart: 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
	vml: 'application/vnd.openxmlformats-officedocument.vmlDrawing',
	core: 'application/vnd.openxmlformats-package.core-properties+xml',
	app: 'application/vnd.openxmlformats-officedocument.extended-properties+xml',
	rels: 'application/vnd.openxmlformats-package.relationships+xml',
	xml: 'application/xml',
	printerSettings: 'application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings',
	sheetMetadata: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml',
} as const;

const STRICT_SPREADSHEET_NS = 'http://purl.oclc.org/ooxml/spreadsheetml/main';

/** The loaded package with cached relationship and content-type lookups. */
export class SourceIndex {
	readonly contentTypes: ContentTypes;
	private readonly relsCache = new Map<string, Map<string, Relationship>>();
	private readonly textCache = new Map<string, string>();
	private readonly decoder = new TextDecoder('utf-8');
	private readonly lowerNames = new Map<string, string>();
	/** Pays for the blank slots of every chart view of this package. */
	readonly chartPoints = chartPointBudget();

	constructor(
		readonly parts: ReadonlyMap<string, Uint8Array>,
		readonly archive?: ZipArchiveIndex,
	) {
		for (const name of parts.keys()) this.lowerNames.set(name.toLowerCase(), name);
		this.contentTypes = parseContentTypes(this.text('[Content_Types].xml'));
	}

	/** The stored name of a part; OPC part names compare case-insensitively. */
	actual(partName: string): string {
		return this.parts.has(partName)
			? partName
			: (this.lowerNames.get(partName.toLowerCase()) ?? partName);
	}

	has(partName: string): boolean {
		return this.parts.has(this.actual(partName));
	}

	bytes(partName: string): Uint8Array | undefined {
		return this.parts.get(this.actual(partName));
	}

	/** A part's uncompressed size, without inflating a part the loader deferred. */
	byteLength(partName: string): number | undefined {
		const name = this.actual(partName);
		const deferred =
			this.parts instanceof DeferredPartMap ? this.parts.deferredSize(name) : undefined;
		return deferred ?? this.parts.get(name)?.byteLength;
	}

	/** Whether a part is still compressed in the source archive (see {@link DeferredPartMap}). */
	deferred(partName: string): boolean {
		return (
			this.parts instanceof DeferredPartMap &&
			this.parts.deferredSize(this.actual(partName)) !== undefined
		);
	}

	private decode(partName: string): string | undefined {
		const bytes = this.bytes(partName);
		if (!bytes) return undefined;
		const text = this.decoder.decode(bytes);
		return text.charCodeAt(0) === 0xfeff ? text.slice(1) : text;
	}

	/** The Strict conformance of the main part, before its reader-facing namespace mapping. */
	get strict(): boolean {
		const part = this.workbookPart();
		const xml = part && this.decode(part);
		return (
			!!xml?.includes(STRICT_SPREADSHEET_NS) &&
			parseXml(xml, { label: 'XLSX workbook' }).documentElement.namespaceURI ===
				STRICT_SPREADSHEET_NS
		);
	}

	/** The reader's XML view. Original package bytes remain available for signatures and saves. */
	text(partName: string): string | undefined {
		const cached = this.textCache.get(partName);
		if (cached !== undefined) return cached;
		const source = this.decode(partName);
		if (source === undefined) return undefined;
		const text = /^customXml\//i.test(partName) ? source : normalizeStrictMarkup(source);
		this.textCache.set(partName, text);
		return text;
	}

	contentType(partName: string): string | undefined {
		return contentTypeForPart(this.contentTypes, partName);
	}

	/** Relationships declared by `partName` (`''` for the package root). */
	rels(partName: string): Map<string, Relationship> {
		const relsPart = partName === '' ? '_rels/.rels' : relationshipsPartFor(partName);
		let rels = this.relsCache.get(relsPart);
		if (!rels) {
			rels = parseRelationships(this.text(relsPart));
			this.relsCache.set(relsPart, rels);
		}
		return rels;
	}

	/** The part a relationship points at, or `undefined` for external targets. */
	target(partName: string, rel: Relationship): string | undefined {
		if (rel.mode === 'External') return undefined;
		return this.actual(resolvePartPath(partName === '' ? '/' : partName, rel.target));
	}

	/** The first internal target of a relationship type declared by `partName`. */
	targetOfType(partName: string, type: string): string | undefined {
		for (const rel of this.rels(partName).values())
			if (rel.type === type) return this.target(partName, rel);
		return undefined;
	}

	/** The main workbook part (`xl/workbook.xml` in every Excel-written file). */
	workbookPart(): string | undefined {
		const fromRels = this.targetOfType('', RELATIONSHIP_TYPES.officeDocument);
		if (fromRels && this.has(fromRels)) return fromRels;
		return this.has('xl/workbook.xml') ? 'xl/workbook.xml' : undefined;
	}
}

/**
 * Opens a package under the input-size limit and guards it, so that every entry inflates under
 * the part-count, part-size and total limits (see {@link readZipParts}).
 */
export async function openPackage(
	input: Uint8Array | ArrayBuffer,
	limits: Required<XlsxLoadLimits>,
): Promise<JSZip> {
	return openZip(input, {
		...zipLimitsFor(limits),
		createOpenError: (cause) =>
			new Error(
				`Not a valid XLSX package: ${cause instanceof Error ? cause.message : String(cause)}`,
				{ cause },
			),
	});
}

export interface ZipPackageData {
	parts: Map<string, Uint8Array>;
	archive?: ZipArchiveIndex;
}

/**
 * Unzips a package into raw parts and (when supported) retains its {@link ZipArchiveIndex} so
 * `saveXlsx` can pass unchanged carried entries through without re-inflating/re-deflating them.
 * Falls back cleanly to JSZip for ZIP64, multidisk, or unsupported archives.
 */
export async function readZipPackage(
	input: Uint8Array | ArrayBuffer,
	limits: XlsxLoadLimits = {},
): Promise<ZipPackageData> {
	const resolved = resolveLoadLimits(limits);
	const bytes = input instanceof Uint8Array ? input : new Uint8Array(input);
	const zipOpts = {
		...zipLimitsFor(resolved),
		createOpenError: (cause: unknown) =>
			new Error(
				`Not a valid XLSX package: ${cause instanceof Error ? cause.message : String(cause)}`,
				{ cause },
			),
	};
	const archive = indexZipArchive(bytes, zipOpts);
	if (archive) {
		const parts = new DeferredPartMap();
		const entries = new Map<string, ZipArchiveEntry>();
		let alreadyRead = 0;
		for (let i = 0; i < archive.order.length; i++) {
			const name = archive.order[i]!;
			const entry = archive.entries.get(name);
			if (!entry) continue;
			// The saved workbook can outlive the caller's input buffer.
			const ownedEntry = {
				...entry,
				nameBytes: new Uint8Array(entry.nameBytes),
				compressedData: new Uint8Array(entry.compressedData),
			};
			entries.set(name, ownedEntry);
			if (entry.directory) continue;
			const inflate = (before: number) => {
				try {
					return inflateZipEntry(ownedEntry, { limits: zipOpts, alreadyRead: before });
				} catch (error) {
					if (error instanceof ZipLimitError || isWorkbookTooLargeError(error)) throw error;
					throw zipOpts.createOpenError(error);
				}
			};
			const partName = name.replace(/^\//, '');
			if (defersEntry(partName, entry.uncompressedSize)) {
				const before = alreadyRead;
				parts.defer(partName, entry.uncompressedSize, () => inflate(before));
				alreadyRead += entry.uncompressedSize;
				continue;
			}
			const inflated = inflate(alreadyRead);
			alreadyRead += inflated.byteLength;
			parts.set(partName, inflated);
		}
		return { parts, archive: { ...archive, entries } };
	}
	const zip = await openPackage(input, resolved);
	const parts = new Map<string, Uint8Array>();
	for (const entry of Object.values(zip.files)) {
		if (entry.dir) continue;
		parts.set(entry.name.replace(/^\//, ''), await entry.async('uint8array'));
	}
	return { parts };
}

/**
 * Unzips a package into raw parts, enforcing the size and part-count limits (see
 * {@link XlsxLoadLimits}). Declared sizes give a cheap early reject; the real guard
 * (`opc/zip-limits`) counts inflated bytes while streaming each entry.
 */
export async function readZipParts(
	input: Uint8Array | ArrayBuffer,
	limits: XlsxLoadLimits = {},
): Promise<Map<string, Uint8Array>> {
	return (await readZipPackage(input, limits)).parts;
}
