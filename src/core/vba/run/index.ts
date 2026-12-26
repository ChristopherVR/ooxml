// The page's side of running macros (`ooxml-core/vba/run`): the message protocol between the page
// and the macro Worker, its validators, the host object table a product fills, and `VbaRunner`,
// which drives a Worker under the run limits. DOM-free; the Worker itself is
// `ooxml-core/vba/worker`, and `ooxml-ui/vba/host` starts one inside a sandboxed frame.
export { Deadline, SYSTEM_TIMERS, type VbaTimers } from './deadline';
export { VbaHostError, VbaHostObjects, type VbaHostHandler } from './host-objects';
export {
	bindVbaUserForm,
	bindVbaUserForms,
	type VbaUserFormAction,
	type VbaUserFormBinding,
	type VbaUserFormControl,
	type VbaUserFormControlState,
	type VbaUserFormOptions,
	type VbaUserFormState,
} from './user-form';
export type { VbaOfficeHost, VbaOfficeBindings } from './office';
export type { PresentationShapeChange, PresentationShapePort } from './presentation-shapes';
export { excelVbaHost, type VbaWorksheetPort } from './office-excel';
export type { ExcelLinkedBook, VbaLinkedSheetPort } from './excel-linked';
export type { ExcelApplicationState, VbaWorkbookEvent, VbaWorksheetEvent } from './excel-events';
export {
	readBasicVbaProject,
	listOpenDocumentBasicModules,
	inspectBasicVbaProject,
	type BasicVbaProject,
	type BasicVbaModuleInfo,
} from './basic-project';
export type { BasicModuleSelection } from '../basic-library';
export { VBA_CONTROL_EVENTS } from './control-owners';
export { calcVbaHost } from './calc-host';
export { writerVbaHost } from './writer-host';
export { impressVbaHost } from './impress-host';
export { basicVbaModule, basicVbaModule as calcVbaModule, plainBasicModule } from './basic-module';
export { wordVbaHost } from './office-word';
export type { WordFormField, WordFormFieldChange, WordStoryPort } from './word-story';
export {
	powerPointVbaHost,
	visioVbaHost,
	type VbaOfficePage,
	type VbaOfficeShape,
} from './office-documents';
export {
	DEFAULT_VBA_RUN_LIMITS,
	VBA_RUN_PROTOCOL,
	type VbaControlEventName,
	type VbaDocumentObject,
	type VbaHostClass,
	type VbaHostEvent,
	type VbaHostMember,
	type VbaHostRequest,
	type VbaLoadRequest,
	type VbaPageMessage,
	type VbaRunDiagnostic,
	type VbaRunErrorInfo,
	type VbaRunLimits,
	type VbaRunModule,
	type VbaRunProcedure,
	type VbaRunResult,
	type VbaUiRequest,
	type VbaWorkerMessage,
} from './protocol';
export {
	VbaRunner,
	type VbaLoadResult,
	type VbaRunProgram,
	type VbaRunUi,
	type VbaRunnerOptions,
	type VbaWorkerChannel,
} from './runner';
export { parsePageMessage, parseWorkerMessage } from './validate';
export type {
	VbaBreakpoint,
	VbaDebugCommand,
	VbaDebugFrame,
	VbaDebugLocal,
	VbaDebugLocation,
	VbaDebugMember,
	VbaDebugPause,
	VbaDebugSettings,
	VbaDebugValue,
	VbaEvaluation,
	VbaEvaluationError,
	VbaPauseHandler,
	VbaSourceLine,
} from './debug';
export {
	DEFAULT_WIRE_BUDGET,
	VbaProtocolError,
	type VbaWireArray,
	type VbaWireBudget,
	type VbaWireNumberType,
	type VbaWireObject,
	type VbaWireValue,
} from './wire';
