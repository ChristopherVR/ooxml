/**
 * The cheap tests a loader makes before it loads the VBA inspection (`ooxml-core/opc/vba`), kept
 * apart from the tables of `vba-content-types` so a product's eager code carries only these.
 */
import type { VbaPackageReader } from './vba-part';
import type { EditVbaInZipOptions, VbaLoad } from './vba-product';
import type JSZip from 'jszip';

/** Whether a ZIP item or part name is named like a VBA project part (`.../vbaProject.bin`). */
export const isVbaProjectPartName = (name: string): boolean =>
	/(?:^|\/)vbaProject\.bin$/i.test(name);

/**
 * Whether a main-part content type may be macro-enabled: every Office macro-enabled type, and none
 * of the macro-free ones, contains `macroEnabled`. `isMacroEnabledMainType` gives the exact answer.
 */
export const mayBeMacroEnabledType = (contentType: string | undefined): boolean =>
	contentType !== undefined && /macroenabled/i.test(contentType);

/** Whether a relationship type relates a VBA project or an Excel 4.0 macro sheet, in any mode. */
export const isMacroRelationshipType = (type: string): boolean =>
	/\/(?:vbaProject|xl(?:Intl)?Macrosheet)$/.test(type);

/**
 * The macros a product load reports (see `readVbaForLoad`), read only when the package shows a
 * sign of them (a macro-enabled main type, a project or macro-sheet relationship from the main
 * part, or a part named like a project): only then is `opc/vba` loaded, so a plain file parses
 * and downloads nothing more.
 */
export const readShownVba = async (
	mainType: string | undefined,
	relationships: Iterable<{ readonly type: string }>,
	names: Iterable<string>,
	reader: (opc: typeof import('./vba')) => VbaPackageReader,
	noun: string,
): Promise<VbaLoad> => {
	if (
		!mayBeMacroEnabledType(mainType) &&
		![...relationships].some((rel) => isMacroRelationshipType(rel.type)) &&
		![...names].some(isVbaProjectPartName)
	)
		return {};
	const opc = await import('./vba');
	return opc.readVbaForLoad(reader(opc), noun);
};

/** `editVbaInZip`, loading `opc/vba` only for a save that changes the project. */
export const editVbaLazily = (
	zip: JSZip,
	project: Uint8Array | null,
	options?: EditVbaInZipOptions,
): Promise<unknown> => import('./vba').then((opc) => opc.editVbaInZip(zip, project, options));
