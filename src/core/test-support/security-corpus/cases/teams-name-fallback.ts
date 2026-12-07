import { detectOfficeKind } from '../../../teams/model';
import type { SecurityCase } from '../case';

export const cases: readonly SecurityCase[] = [
	{
		name: 'attachment classification uses MIME only when the extension is unrecognized',
		limits: { ms: 2_000, heapMb: 64 },
		run() {
			const mime = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
			return [
				detectOfficeKind('report.unknown-extension', mime),
				detectOfficeKind('report.xlsx', mime),
				detectOfficeKind('report.unknown-extension'),
			];
		},
		expected: ['docx', 'xlsx', 'other'],
	},
];
