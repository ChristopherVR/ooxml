/**
 * The cheap tests a loader makes before it loads the VBA inspection (`ooxml-core/opc/vba`), kept
 * apart from the tables of `vba-content-types` so a product's eager code carries only these.
 */
import type { VbaDescriptor, VbaPackageReader } from './vba-part';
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

/**
 * A content type as media types compare (RFC 2045 5.1): without its parameters and surrounding
 * white space, ASCII case-insensitive, as Office reads `...macroenabled.main+xml`.
 */
export const mediaTypeKey = (contentType: string): string =>
	contentType
		.split(';', 1)[0]!
		.trim()
		.replace(/[A-Z]/g, (c) => String.fromCharCode(c.charCodeAt(0) + 32));

/** Whether a relationship type relates a VBA project or an Excel 4.0 macro sheet, in any mode. */
export const isMacroRelationshipType = (type: string): boolean =>
	/\/(?:vbaProject|xl(?:Intl)?Macrosheet)$/.test(type);

/**
 * Whether a save must not keep the package's project as it is: a project related (or a project
 * relationship left unresolved) that the package does not trust. Word and PowerPoint remove it on
 * every save, Visio refuses to edit the drawing until it is removed. A stray project part nothing
 * relates to is inert and kept, like any other unknown part.
 */
export const hasUntrustedVbaProject = (vba: VbaDescriptor | undefined): boolean =>
	!!vba && !vba.trusted && (vba.hasProject || vba.suspicion.includes('unresolved-project'));

/**
 * Whether a package shows a sign of macros: a macro-enabled main type, a project or macro-sheet
 * relationship from the main part, or a part named like a project. The type and relationships
 * must be parsed values (character references resolved), never a regular expression over XML.
 */
export const showsVba = (
	mainType: string | undefined,
	relationships: Iterable<{ readonly type: string }>,
	names: Iterable<string>,
): boolean =>
	mayBeMacroEnabledType(mainType) ||
	[...relationships].some((rel) => isMacroRelationshipType(rel.type)) ||
	[...names].some(isVbaProjectPartName);

/**
 * The macros a product load reports (see `readVbaForLoad`) for the main part it loaded, read only
 * when the package {@link showsVba}: only then is `opc/vba` loaded, so a plain file parses and
 * downloads nothing more.
 */
export const readShownVba = async (
	mainPart: string,
	mainType: string | undefined,
	relationships: Iterable<{ readonly type: string }>,
	names: Iterable<string>,
	reader: (opc: typeof import('./vba')) => VbaPackageReader,
	noun: string,
): Promise<VbaLoad> => {
	if (!showsVba(mainType, relationships, names)) return {};
	const opc = await import('./vba');
	return opc.readVbaForLoad(reader(opc), noun, mainPart);
};

/** `editVbaInZip`, loading `opc/vba` only for a save that changes the project. */
export const editVbaLazily = (
	zip: JSZip,
	project: Uint8Array | null,
	options?: EditVbaInZipOptions,
): Promise<unknown> => import('./vba').then((opc) => opc.editVbaInZip(zip, project, options));
