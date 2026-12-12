import { deleteAutosaveSnapshot, getRecoveryVersions } from 'ooxml-ui/pptx';
import type { AutosaveRecord, DocumentStorage } from 'ooxml-ui/pptx';

export type RecoveryVersion = AutosaveRecord;
export const getVersions = getRecoveryVersions;

/** Preserve the public path-only API. The panel always supplies the exact version it showed. */
export async function deleteVersion(
	filePath: string,
	storage?: DocumentStorage,
	version?: RecoveryVersion,
): Promise<void> {
	const expected = version ?? (await getVersions(filePath, storage))[0];
	if (expected && expected.key === filePath)
		await deleteAutosaveSnapshot(filePath, storage, expected);
}

export { formatRecoverySize as formatFileSize } from 'ooxml-ui/pptx';
