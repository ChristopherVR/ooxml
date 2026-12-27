/** The Equation tab's strings in English: `equations.ts` has the other languages. */
import { EQUATION_LABELS } from 'ooxml-core/docx/ui';

export const enEquations = {
	...(Object.fromEntries(EQUATION_LABELS.map((label) => [label, label])) as Record<
		(typeof EQUATION_LABELS)[number],
		string
	>),
	'tab.equation': 'Equation',
} as const;
