import { replaceText } from '../../../xlsx/edit/find';
import type { SecurityCase } from '../case';

const full = 'a'.repeat(32_000);

export const cases: readonly SecurityCase[] = [
	{
		// One regular expression for the whole query tried every split of the text between its `*`.
		name: 'a find query with many wildcards does not backtrack over a long cell',
		limits: { ms: 2000, heapMb: 64 },
		run: () => replaceText(full, { text: '*a*a*a*a*b' }, 'x') === full,
		expected: true,
	},
	{
		// 32,000 times 20,000 characters were joined before anything looked at their length.
		name: 'a replacement stops growing where a cell ends',
		limits: { ms: 2000, heapMb: 64 },
		run: () => replaceText(full, { text: 'a' }, 'b'.repeat(20_000)) === full,
		expected: true,
	},
];
