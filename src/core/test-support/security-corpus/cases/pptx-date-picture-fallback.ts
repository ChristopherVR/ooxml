import { substituteFieldText } from '../../../pptx/core/utils/text-field-substitution';
import type { SecurityCase } from '../case';

export const cases: readonly SecurityCase[] = [
	{
		name: 'an unfamiliar PowerPoint date format keeps its saved text and leaves known fields usable',
		limits: { ms: 1_000, heapMb: 64 },
		run() {
			const now = new Date(2026, 10, 6, 15, 7, 9);
			const master = { now, locale: 'en-US', dateFormat: 'datetime5' };

			return {
				unfamiliar: substituteFieldText('Saved date', 'datetimeFutureFormat', master),
				standard: substituteFieldText('Old date', 'DateTime1', master),
				explicit: substituteFieldText('Old date', 'datetimeyyyy-MM-dd', master),
				master: substituteFieldText('Old date', 'datetime', master),
				slideNumber: substituteFieldText('Old number', 'slidenum', {
					...master,
					slideNumber: 4,
				}),
			};
		},
		expected: {
			unfamiliar: 'Saved date',
			standard: '11/6/2026',
			explicit: '2026-11-06',
			master: '06-Nov-26',
			slideNumber: '4',
		},
	},
];
