import { describe, expect, it } from 'vitest';
import { namesChartExPart } from './prepare-embedded';

const bytes = (text: string) => new TextEncoder().encode(text);

describe('the ChartEx fallback is read only for a package that names a ChartEx part', () => {
	it('finds the part name in any letter case', () => {
		expect(namesChartExPart(bytes('PK..xl/charts/chartEx1.xml..'))).toBe(true);
		expect(namesChartExPart(bytes('PK..XL/Charts/ChartEx12.xml'))).toBe(true);
	});

	it('finds nothing in a Word document or a workbook with classic charts only', () => {
		expect(namesChartExPart(bytes('PK..word/document.xml..'))).toBe(false);
		expect(namesChartExPart(bytes('PK..xl/charts/chart1.xml..xl/charts/chartE'))).toBe(false);
		expect(namesChartExPart(new Uint8Array())).toBe(false);
	});
});
