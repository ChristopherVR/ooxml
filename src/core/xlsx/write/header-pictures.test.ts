import { strFromU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from './index';

describe('header and footer pictures without a drawing to keep', () => {
	it('writes them, and reads them back with their place, size and name', async () => {
		const workbook = await loadXlsx(await saveXlsx(createWorkbook()));
		const partName = 'xl/media/image1.png';
		const picture = Uint8Array.of(137, 80, 78, 71, 13, 10, 26, 10, 1);
		(workbook.source!.parts as Map<string, Uint8Array>).set(partName, picture);
		const sheet = workbook.sheets[0]!;
		sheet.headerFooterImages = {
			LH: { partName, contentType: 'image/png', widthPt: 30, heightPt: 15, title: 'A & "B"' },
			RF: { partName, contentType: 'image/png', widthPt: 12.5, heightPt: 8, title: 'Two' },
		};
		const file = await saveXlsx(workbook);
		const parts = unzipSync(file);
		expect(Object.keys(parts).filter((name) => name.endsWith('.vml'))).toHaveLength(1);
		expect(strFromU8(parts['xl/worksheets/sheet1.xml']!)).toContain('<legacyDrawingHF r:id=');
		const again = await loadXlsx(file);
		expect(again.sheets[0]?.headerFooterImages).toMatchObject({
			LH: { widthPt: 30, heightPt: 15, title: 'A & "B"' },
			RF: { widthPt: 12.5, heightPt: 8, title: 'Two' },
		});
		const part = again.sheets[0]?.headerFooterImages?.LH?.partName ?? '';
		expect(again.source?.parts.get(part)).toEqual(picture);
	});
});
