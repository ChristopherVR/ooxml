import type { ZipLimits } from '../opc/zip-limits';

/**
 * Size limits a DOCX package is read and saved under; each field left out keeps its default. The
 * defaults guard against zip bombs and runaway memory use; a host that expects very large
 * documents raises them explicitly.
 */
export interface DocxLoadLimits {
	/** Largest accepted package, compressed (default 50 MiB). */
	maxInputBytes?: number;
	/** Largest number of parts (zip entries) (default 5,000). */
	maxParts?: number;
	/** Largest inflated size of one part (default 200 MiB). */
	maxPartBytes?: number;
	/** Largest total inflated size of all parts (default 200 MiB). */
	maxTotalBytes?: number;
	/** Largest `word/document.xml`, inflated (default 25 MiB). */
	maxDocumentPartBytes?: number;
	/** Most paragraphs, and most table cells, read from a binary .doc (its reader's own limit by default). */
	maxDocParagraphs?: number;
}

/** The limits a DOCX load applies unless the caller raises (or lowers) them. */
export const DEFAULT_DOCX_LOAD_LIMITS: Readonly<
	Required<Omit<DocxLoadLimits, 'maxDocParagraphs'>>
> = {
	maxInputBytes: 50 * 1024 * 1024,
	maxParts: 5000,
	maxPartBytes: 200 * 1024 * 1024,
	maxTotalBytes: 200 * 1024 * 1024,
	maxDocumentPartBytes: 25 * 1024 * 1024,
};

/** Resolved limits: the zip guard's and the main document part's. */
export interface ResolvedDocxLimits {
	zip: ZipLimits & Required<Pick<ZipLimits, 'maxInputBytes' | 'maxEntryBytes' | 'maxTotalBytes'>>;
	maxDocumentPartBytes: number;
}

/**
 * The defaults overridden by `limits`. Every given value must be a positive finite number, so a
 * computed value (`NaN`, `Infinity`) cannot switch a guard off by accident.
 */
export function resolveDocxLimits(limits: DocxLoadLimits = {}): ResolvedDocxLimits {
	const resolved = {
		maxInputBytes: checkedLimit(
			'maxInputBytes',
			Object.hasOwn(limits, 'maxInputBytes') ? limits.maxInputBytes : undefined,
		),
		maxParts: checkedLimit(
			'maxParts',
			Object.hasOwn(limits, 'maxParts') ? limits.maxParts : undefined,
		),
		maxPartBytes: checkedLimit(
			'maxPartBytes',
			Object.hasOwn(limits, 'maxPartBytes') ? limits.maxPartBytes : undefined,
		),
		maxTotalBytes: checkedLimit(
			'maxTotalBytes',
			Object.hasOwn(limits, 'maxTotalBytes') ? limits.maxTotalBytes : undefined,
		),
		maxDocumentPartBytes: checkedLimit(
			'maxDocumentPartBytes',
			Object.hasOwn(limits, 'maxDocumentPartBytes') ? limits.maxDocumentPartBytes : undefined,
		),
	};
	return {
		zip: {
			maxInputBytes: resolved.maxInputBytes,
			maxEntries: resolved.maxParts,
			maxEntryBytes: resolved.maxPartBytes,
			maxTotalBytes: resolved.maxTotalBytes,
			label: 'DOCX',
		},
		maxDocumentPartBytes: resolved.maxDocumentPartBytes,
	};
}

function checkedLimit(
	name: keyof typeof DEFAULT_DOCX_LOAD_LIMITS,
	value: number | undefined,
): number {
	if (value === undefined) return DEFAULT_DOCX_LOAD_LIMITS[name];
	if (!Number.isFinite(value) || value <= 0)
		throw new RangeError(`limits.${name} must be a positive finite number`);
	return value;
}
