// The VBA area (`ooxml-core/vba`): the project model of an Office package's macros over the
// [MS-OVBA] codec. Read a trusted project, list its modules, procedures and macros, edit modules
// under VBA's naming rules, and save it back through `ooxml-core/opc/vba` (which keeps the trust
// rule and drops the signatures a change invalidates). DOM-free, never in the root entry, and it
// runs nothing: running macros is `ooxml-core/vba/run` (the page) and `ooxml-core/vba/worker`.
export { VbaModelError, type VbaModelErrorCode } from './errors';
export { readOpenDocumentBasicModule, type BasicDocumentKind } from './basic-source';
/** @internal What `ooxml-core/vba/run` loads from this entry on demand. */
export { groupBasicModules, listBasicLibraries, readBasicLibraries } from './basic-library';
/** @internal */
export { openBasicPackage } from './basic-source';
export type { ExcelMacroOptions, ProcedureEdit } from './excel-options';
export type { VbaWorksheetModule } from './worksheet-modules';
export { DEFAULT_VBA_MODEL_LIMITS, resolveVbaModelLimits, type VbaModelLimits } from './limits';
export { highlightVbaCode, type VbaHighlightRange } from './highlight';
export {
	listVbaProcedures,
	macrosOf,
	type VbaAutoExecInfo,
	type VbaMacroInfo,
	type VbaProcedureInfo,
} from './macros';
export {
	checkVbaModuleName,
	isVbaReservedWord,
	MAX_MODULE_NAME_LENGTH,
	nextVbaModuleName,
	vbaNameProblemMessage,
	type VbaNameProblem,
	type VbaNameScope,
} from './names';
export { VbaProjectModel } from './project';
export {
	readVbaProject,
	readVbaProjectBin,
	readVbaProjectParts,
	type ReadVbaProjectBinOptions,
	type ReadVbaProjectOptions,
	type VbaProjectRead,
} from './read';
export {
	normalizeVbaCode,
	splitVbaModuleSource,
	type VbaModuleAttribute,
	type VbaModuleSource,
} from './source';
export type {
	VbaHostProduct,
	VbaModuleInfo,
	VbaModuleKind,
	VbaProtectionInfo,
	VbaReadDiagnostic,
	VbaReferenceInfo,
	VbaRunnableModule,
	VbaSignatureInfo,
	VbaUserFormDesign,
	VbaUserFormControlDesign,
} from './types';
export {
	createVbaProjectModel,
	preparePresentationProject,
	saveVbaProject,
	type CreateVbaProjectOptions,
	type VbaDocumentModule,
	type SaveVbaProjectOptions,
	type SaveVbaProjectResult,
} from './write';
