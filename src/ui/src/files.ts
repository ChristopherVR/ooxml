/**
 * The cloud file browser, the open-from-a-link dialog, the connected-services list, the save progress
 * text and the save conflict dialog, without the rest of `ooxml-ui/controls` (the chart format pane, the share dialog and what they load). The
 * Office suite, which compiles this package from source (scripts/suite/suite-source.mjs), imports
 * it as `ooxml-ui/files`: as a module graph of its own it keeps those out of the chunks every suite
 * screen and editor loads. It is not a published entry, since a separate entry in the package
 * build would split the chunk `ooxml-ui/controls` shares with it (1.2 KB more gzipped there);
 * packages import the same definitions from `ooxml-ui/controls`.
 */
export {
	DEFAULT_CLOUD_FILES_LABELS,
	defineCloudFiles,
	OfficeUiCloudFiles,
	type OfficeCloudFileOpenDetail,
	type OfficeCloudFileOpenEvent,
	type OfficeCloudFilesLabels,
} from './files/cloud-files';
export { CLOUD_MARK_PATH } from './files/cloud-dialog';
export { defineCloudLink } from './files/cloud-link';
export {
	DEFAULT_CONNECTED_SERVICES_LABELS,
	defineConnectedServices,
	type OfficeConnectedServicesLabels,
} from './files/connected-services';
export {
	SAVE_PROGRESS_TEXT,
	saveProgressLabel,
	saveProgressStepChanged,
} from './files/save-progress-label';
export { askOfficeSaveConflict } from './files/ask-save-conflict';
