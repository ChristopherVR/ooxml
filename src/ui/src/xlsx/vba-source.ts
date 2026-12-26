import type { VbaProjectRead } from 'ooxml-core/vba';
import type { Workbook } from 'ooxml-core/xlsx';

/** The VBA project of a loaded workbook, read when it is asked for; undefined without one. */
export function workbookVbaSource(
	workbook: Workbook | undefined,
): { suspicious: boolean; read: () => Promise<VbaProjectRead> } | undefined {
	const descriptor = workbook?.vba;
	if (!descriptor?.hasProject && !descriptor?.suspicious) return undefined;
	const parts = workbook?.source?.parts;
	return {
		suspicious: !parts || !descriptor.trusted || descriptor.suspicious,
		read: async () => {
			const { readVbaProjectParts } = await import('ooxml-core/vba');
			const read = parts && (await readVbaProjectParts(parts));
			if (read && read.status !== 'none') return read;
			return {
				status: 'untrusted',
				suspicion: descriptor.suspicion,
				message: 'The workbook VBA project cannot be resolved.',
			};
		},
	};
}
