import { describe, expect, it } from 'vitest';
import { createWorkbook } from '../../workbook';
import { nameBoxNames } from './name-resolve';

describe('name box names', () => {
	it('lists visible range names only, leaving out slicer caches and constants', () => {
		const workbook = createWorkbook();
		workbook.definedNames.push(
			{ name: 'Sales', formula: 'Sheet1!$A$1:$B$4' },
			{ name: 'Slicer_Region', formula: '#N/A' },
			{ name: 'Rate', formula: '0.2' },
			{ name: 'Secret', formula: 'Sheet1!$C$1', hidden: true },
			{ name: 'Elsewhere', formula: 'Sheet1!$D$1', localSheet: 3 },
		);
		expect(nameBoxNames(workbook, 0).map((named) => named.name)).toEqual(['Sales']);
	});
});
