// What a loaded workbook's macro project and ribbon were, and which worksheet each document module
// of the project belongs to, kept beside the model. Apart from the code that reads, names and checks
// them, which needs the package reader: a room only moves this state with its workbook and sheets.
import { sharedWeakMap } from '../opc/shared-state';
import type { VbaWorksheetModule } from '../vba/worksheet-modules';
import type { Workbook, Worksheet } from './model';

export interface RibbonSource {
	links: string[];
	parts: Map<string, { type: string | undefined; digest: Uint8Array }>;
	withoutRelationships: Set<string>;
}

interface ProjectSource {
	readonly ribbon: RibbonSource | undefined;
	readonly project: string | undefined;
	readonly digests: ReadonlyMap<string, Uint8Array>;
	readonly sheets: ReadonlyMap<string, { id: number; digest: Uint8Array; rels?: Uint8Array }>;
}

// A load, a collaborative clone and a save can run in three different bundles.
// The public source map and its typed arrays are mutable, even with a frozen descriptor.
const originals = sharedWeakMap<object, ProjectSource>('xlsx.projectSource.v3');

export const projectSourceOf = (book: Workbook): ProjectSource | undefined =>
	originals.get(book) ?? (book.source && originals.get(book.source.parts));

export function setProjectSource(book: Workbook, source: ProjectSource): void {
	originals.set(book, source);
	if (book.source) originals.set(book.source.parts, source);
}

export function copyProjectSource(base: Workbook, copy: Workbook): void {
	const source = projectSourceOf(base);
	if (source) setProjectSource(copy, source);
}

// The project's document modules survive a sheet deletion. Keep the original associations
// outside undo history so an undo can restore a binding but a new sheet cannot inherit one.
// A binary importer, edit session and host may each have a different bundle of this module.
export const projectSheets = sharedWeakMap<Workbook, Map<number, string>>('xlsx.projectSheets.v1');
export const projectNames = sharedWeakMap<Workbook, string>('xlsx.projectNames.v1');
export const macroSheets = sharedWeakMap<Workbook, Set<string>>('xlsx.macroSheets.v1');
export interface AddedSheet extends VbaWorksheetModule {
	readonly id: number;
}
export interface SheetChanges {
	readonly allocated: Map<string, AddedSheet>;
	readonly reserved: Set<string>;
	attached: Set<string>;
	detachedEdits: boolean;
	detachedNames?: string[];
	editedOriginals?: string[];
	deletedLocally?: Map<number, string>;
}
export const changes = sharedWeakMap<Workbook, SheetChanges>('xlsx.sheetModuleChanges.v1');

export function rememberProjectSheets(book: Workbook): void {
	if (projectSheets.has(book)) return;
	if (book.codeName) projectNames.set(book, book.codeName.toLowerCase());
	const bindings = new Map<number, string>();
	for (const sheet of book.sheets) {
		// Some Excel producers omit code names, even on a workbook with a
		// project. Distinguish those from new, unbound collaborative sheets.
		bindings.set(sheet.sheetId, sheet.codeName?.toLowerCase() ?? '');
	}
	projectSheets.set(book, bindings);
	if (book.vba?.macroSheets && !macroSheets.has(book)) {
		const paths = new Set<string>();
		for (const sheet of book.sheets) {
			if (sheet.carriedSheet === 'macro' && sheet.partName) paths.add(sheet.partName);
		}
		macroSheets.set(book, paths);
	}
}

/** Preserve original module identities before applying remote edits to a workbook copy. */
export function copyProjectBindings(base: Workbook, copy: Workbook): void {
	if (base === copy) return;
	projectSheets.delete(copy);
	projectNames.delete(copy);
	macroSheets.delete(copy);
	changes.delete(copy);
	const bindings = projectSheets.get(base);
	if (!bindings) {
		if (!base.vba?.trusted && !base.vba?.macroSheets) return;
		rememberProjectSheets(base);
	}
	projectSheets.set(copy, new Map(projectSheets.get(base)));
	const name = projectNames.get(base);
	if (name) projectNames.set(copy, name);
	const paths = macroSheets.get(base);
	if (paths) macroSheets.set(copy, new Set(paths));
	const state = changes.get(base);
	if (state) changes.set(copy, structuredClone(state));
}

/** Concurrent inserts may assign the same numeric sheet id on two clients.
 * Only a sheet already identified by its local room key may carry its
 * editor-created module to a different id. Never move a loaded binding. */
export function moveAddedSheetBinding(book: Workbook, sheet: Worksheet, id: number): boolean {
	const key = sheet.codeName?.toLowerCase();
	const state = changes.get(book);
	if (!key || !state || sheet.partName || sheet.carriedSheet || projectSheets.get(book)?.has(id))
		return false;
	const added = state.allocated.get(key);
	if (!added || added.id !== sheet.sheetId || added.name !== sheet.codeName) return false;
	if (added.id === id) return true;
	for (const other of state.allocated.values()) if (other.id === id) return false;
	state.allocated.set(key, { ...added, id });
	return true;
}
