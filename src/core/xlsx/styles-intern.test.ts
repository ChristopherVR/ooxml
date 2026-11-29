import { describe, expect, it } from 'vitest';
import type { CellStyle } from './model';
import { stableKey } from './stable-key';
import { internStyle, styleKey } from './styles';
import { createWorkbook, defaultCellStyle } from './workbook';

describe('styleKey and internStyle', () => {
	it('produces the exact same canonical JSON as stableKey across style shapes', () => {
		const samples: CellStyle[] = [
			defaultCellStyle(),
			{
				font: {
					name: 'Aptos',
					size: 12,
					bold: true,
					italic: true,
					strike: true,
					underline: 'double',
					vertAlign: 'superscript',
					family: 2,
					scheme: 'major',
					color: { theme: 4, tint: -0.25 },
				},
				fill: {
					type: 'gradient',
					gradient: 'linear',
					degree: 90,
					stops: [
						{ position: 0, color: { rgb: 'FF0000' } },
						{ position: 1, color: { indexed: 64, auto: true } },
					],
				},
				border: {
					top: { style: 'thin', color: { rgb: '000000' } },
					bottom: { style: 'double' },
					diagonal: { style: 'hair', color: { theme: 1 } },
					diagonalUp: true,
					diagonalDown: false,
				},
				numFmt: '#,##0.00;"neg"',
				alignment: {
					horizontal: 'center',
					vertical: 'top',
					wrapText: true,
					shrinkToFit: false,
					indent: 2,
					textRotation: 45,
					readingOrder: 1,
				},
				protection: { locked: false, hidden: true },
				cellStyleName: 'Heading 1',
				quotePrefix: true,
				pivotButton: true,
			},
		];
		for (const style of samples) expect(styleKey(style)).toBe(stableKey(style));
	});

	it('indexes externally pushed styles and deduplicates without quadratic scans', () => {
		const wb = createWorkbook({ sheets: ['S'] });
		const external: CellStyle = {
			...defaultCellStyle(),
			font: { name: 'Arial', size: 14, bold: true },
		};
		wb.styles.push(external);
		const externalId = wb.styles.length - 1;
		expect(internStyle(wb, structuredClone(external))).toBe(externalId);

		for (let i = 0; i < 600; i++) {
			const s: CellStyle = {
				...defaultCellStyle(),
				font: {
					name: 'Calibri',
					size: 10 + (i % 10),
					color: { rgb: i.toString(16).padStart(6, '0') },
				},
			};
			const id = internStyle(wb, s);
			expect(internStyle(wb, structuredClone(s))).toBe(id);
		}
		expect(wb.styles.length).toBe(externalId + 1 + 600);
	});
});
