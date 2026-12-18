import { AUTOMATIC_SPACING_LABEL } from '../../../../ui/src/docx/automatic-spacing-label';
import type { SecurityCase } from '../case';

export const cases: readonly SecurityCase[] = [
	{
		// The label was read with two `.+` runs around ` lines (`, so every repeat of that text
		// rescanned the rest of the label (js/polynomial-redos).
		name: 'a long line-spacing label is read in linear time',
		limits: { ms: 1500, heapMb: 128 },
		run() {
			const hostile = `Automatic ${'a lines (a'.repeat(40_000)}`;
			return {
				hostile: AUTOMATIC_SPACING_LABEL.exec(hostile),
				real: AUTOMATIC_SPACING_LABEL.exec('Automatic 1.1 lines (264/240)')?.slice(1),
			};
		},
		expected: { hostile: null, real: ['1.1', '264/240'] },
	},
];
