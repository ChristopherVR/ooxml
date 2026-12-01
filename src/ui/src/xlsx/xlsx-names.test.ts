import type { Workbook } from 'ooxml-core/xlsx';
import { describe, expect, it } from 'vitest';

import { workbookChartTheme } from './chart-format-source';

// A scheme colour name read from an xlsx chart is looked up in the workbook
// theme colours; a name that is only a member of Object.prototype is an unknown name.
describe('workbook chart theme names', () => {
	for (const name of ['constructor', '__proto__', 'toString', 'valueOf', 'hasOwnProperty']) {
		it(`resolves ${name} like an unknown scheme colour`, () => {
			const theme = workbookChartTheme({ theme: { colors: [] } } as unknown as Workbook);
			expect(theme.scheme('accent1')).toMatch(/^#?[0-9a-f]{6}$/i);
			expect(theme.scheme(name)).toBe(theme.scheme('notAName'));
		});
	}
});
