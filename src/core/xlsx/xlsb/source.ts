import { sharedWeakMap } from '../../opc/shared-state';
import { defaultViewWorkbook } from '../named-views';
import { withWorkbookBindings } from '../document-modules';
import type { Workbook } from '../model';
import type { XlsxLoadLimits } from '../read/limits';
import type { VbaProjectModel } from '../../vba/project';
import type { SourceIndex } from '../read/source-index';

interface BinaryPackage {
	original: Uint8Array;
	limits: Required<XlsxLoadLimits>;
	main: string;
	/** A changed dependency graph would invalidate the retained calculation chain. */
	hasCalcChain: boolean;
	strings?: string;
	worksheets: ReadonlyMap<number, string>;
	chartSheets?: ReadonlyMap<number, string>;
	/** Original tab position to projected sheet index. Some macro and dialog sheets are opaque. */
	tabPositions?: ReadonlyMap<number, number>;
	/** Original BrtXF positions, before conversion deduplicates display styles. */
	xfMap: readonly number[];
	fonts: readonly import('../model').Font[];
	styles?: string;
	/** Absent on a sheet without an index, null if ownership cannot be established. */
	indexes: ReadonlyMap<string, string | null>;
}

export function worksheetIndexes(source: SourceIndex, sheets: Iterable<string>) {
	const indexes = new Map<string, string | null>();
	const owners = new Map<string, string>();
	for (const sheet of sheets) {
		for (const rel of source.rels(sheet).values()) {
			if (!rel.type.endsWith('/xlBinaryIndex')) continue;
			const part = source.target(sheet, rel);
			const owner = part && owners.get(part);
			if (owner) indexes.set(owner, null);
			if (part) owners.set(part, sheet);
			if (
				!part ||
				owner ||
				indexes.has(sheet) ||
				source.contentType(part)?.toLowerCase() !== 'application/vnd.ms-excel.binindexws'
			) {
				indexes.set(sheet, null);
			} else indexes.set(sheet, part);
		}
	}
	return indexes;
}

// The public source graph is the conversion to SpreadsheetML. Keep the input for a
// binary copy separate so raw BIFF parts can never leak into that graph or a shared edit.
const packages = sharedWeakMap<Workbook, BinaryPackage>('xlsx.biff12Source.v1');

export function rememberBinaryPackage(book: Workbook, source: BinaryPackage): void {
	packages.set(book, source);
}

export async function saveXlsb(book: Workbook, project?: VbaProjectModel): Promise<Uint8Array> {
	const source = packages.get(book);
	if (!source || book.format !== 'xlsb') throw new Error('The original .xlsb file is unavailable.');
	return withWorkbookBindings(
		book,
		async () => {
			const { writeBinaryPackage } = await import('./write');
			return writeBinaryPackage(defaultViewWorkbook(book), source, project);
		},
		project,
	);
}

export type { BinaryPackage };
