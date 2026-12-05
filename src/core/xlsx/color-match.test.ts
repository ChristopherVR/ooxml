import { describe, expect, it } from 'vitest';
import { fillMatches, fontMatches } from './color-match';
import type { Cell, CellStyle, Workbook } from './model';
import { parseFill } from './read/style-parts';
import { internStyle, styleAt } from './styles';
import { createWorkbook } from './workbook';
import { parseXml } from '../xml/index';

const styled = (wb: Workbook, patch: Partial<CellStyle>): Cell => ({
	value: 1,
	styleId: internStyle(wb, { ...styleAt(wb, 0), ...patch }),
});

describe('colour matching for sort levels and colour filters', () => {
	it('matches a tinted theme colour to the RGB Excel saved for it', () => {
		const wb = createWorkbook();
		// Accent 1, lighter 40%: Excel resolves it to #44B3E1 and saves that in the sort level.
		const cell = styled(wb, {
			fill: { type: 'pattern', pattern: 'solid', fgColor: { theme: 4, tint: 0.3999755851924192 } },
		});
		wb.theme = { ...wb.theme, colors: wb.theme.colors.map((c, i) => (i === 4 ? '156082' : c)) };
		expect(fillMatches(wb, cell, undefined, '#44B3E1')).toBe(true);
		expect(fillMatches(wb, cell, undefined, '#40B3E1')).toBe(false);
		expect(fillMatches(wb, cell, undefined, undefined)).toBe(false);
	});

	it('keeps exact matching for colours without a tint', () => {
		const wb = createWorkbook();
		const red = styled(wb, {
			fill: { type: 'pattern', pattern: 'solid', fgColor: { rgb: 'FFFF0000' } },
		});
		expect(fillMatches(wb, red, undefined, '#FF0000')).toBe(true);
		expect(fillMatches(wb, red, undefined, '#FE0000')).toBe(false);
		expect(fillMatches(wb, { value: 1 }, undefined, undefined)).toBe(true);
		expect(fontMatches(wb, { value: 1 }, undefined, '#000000')).toBe(true);
	});

	it("reads Excel's sort and colour filter format (fgColor with an automatic bgColor)", () => {
		const fill = parseXml(
			'<fill xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><patternFill patternType="solid"><fgColor rgb="FFFF0000"/><bgColor indexed="65"/></patternFill></fill>',
		).documentElement;
		expect(parseFill(fill, undefined, true)).toEqual({
			type: 'pattern',
			pattern: 'solid',
			fgColor: { rgb: 'FFFF0000' },
		});
		const conditional = parseXml(
			'<fill xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill>',
		).documentElement;
		expect(parseFill(conditional, undefined, true)).toMatchObject({ fgColor: { rgb: 'FFFFC7CE' } });
	});
});
