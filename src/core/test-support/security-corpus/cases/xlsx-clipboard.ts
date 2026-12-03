import { cssFamilyName } from '../../../xlsx/edit/clipboard-html';
import { cssFontFamily } from '../../../text/css-font-family';
import type { SecurityCase } from '../case';

export const cases: readonly SecurityCase[] = [
	{
		name: 'a workbook font name cannot add a declaration to clipboard or cell CSS',
		limits: { ms: 1000, heapMb: 64 },
		run() {
			const name = 'Arial;background:url(https://tracker.test/p.gif)';
			const clipboard = cssFamilyName(name) ?? '';
			const stack = cssFontFamily(`A\n;${name}`);
			// With the quoted strings taken out, no declaration or url() is left.
			const bare = (css: string) => css.replace(/"[^"]*"/gu, '""');
			return {
				clipboardQuoted: clipboard.startsWith('"') && clipboard.endsWith('"'),
				clipboardBare: bare(clipboard),
				stackHasBreak: /[\r\n]/u.test(stack),
				stackBare: bare(stack),
			};
		},
		expected: {
			clipboardQuoted: true,
			clipboardBare: '""',
			stackHasBreak: false,
			stackBare: '"", "", "", "", sans-serif',
		},
	},
];
