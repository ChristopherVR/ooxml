import JSZip from 'jszip';
import { expect, it } from 'vitest';

import { loadXlsx } from '../../read';
import { saveXlsx } from '../../write';
import { book, E, engine, get } from '../test-helpers';

it('keeps XNPV payment amounts aligned with their dates through save and reopen', async () => {
	const workbook = book({
		A1: -100,
		A2: 'not a cash flow',
		A3: 25,
		B1: 40_000,
		B2: 40_365,
		B3: 40_730,
		C1: -100,
		C3: 25,
		D1: 40_000,
		D3: 40_730,
		E1: -100,
		E2: 90,
		E3: 25,
		F1: 40_000,
		F2: '40365',
		F3: 40_730,
		G1: 40_000,
		G2: '=1/0',
		G3: 40_730,
		H1: -100,
		H2: 'bad',
		H3: '=NA()',
		I1: -100,
		I2: '=NA()',
		I3: 'bad',
		K1: '=XNPV(0.1,A1:A3,B1:B3)',
		K2: '=XNPV(0.1,C1:C3,D1:D3)',
		K3: '=XNPV(0.1,E1:E3,F1:F3)',
		K4: '=XNPV(0.1,{-100,TRUE,25},{40000,40365,40730})',
		K5: '=XNPV(0.1,A1:A3,G1:G3)',
		K6: '=XNPV(0.1,H1:H3,B1:B3)',
		K7: '=XNPV(0.1,I1:I3,B1:B3)',
		K8: '=XNPV(0.1,E1:E3,B1:B3)',
		K9: '=XNPV(0.1,E1:E3,B1:B2)',
		K10: '=XIRR(E1:E3,B1:B3)',
		K11: '=XNPV(0.1,A:A,B:B)',
	});
	const expectedErrors = {
		K1: E.NUM,
		K2: E.NUM,
		K3: E.NUM,
		K4: E.NUM,
		K5: E.DIV0,
		K6: E.NUM,
		K7: E.NA,
		K9: E.NUM,
		K11: E.NUM,
	};
	const verify = (target: typeof workbook) => {
		for (const [address, error] of Object.entries(expectedErrors)) {
			expect(get(target, address), address).toEqual(error);
		}
		expect(get(target, 'K8')).toBeCloseTo(2.479338843, 8);
		expect(get(target, 'K10')).toBeCloseTo(0.122681206, 8);
	};

	engine(workbook).recalculateAll();
	verify(workbook);
	const bytes = await saveXlsx(workbook);
	const zip = await JSZip.loadAsync(bytes, { checkCRC32: true });
	const sheet = zip.file('xl/worksheets/sheet1.xml');
	expect(sheet).not.toBeNull();
	const xml = await sheet?.async('string');
	const cells = xml?.match(/<c\b[^>]*>[\s\S]*?<\/c>/g);
	for (const address of Object.keys(expectedErrors)) {
		expect(cells?.find((cell) => cell.includes('r="' + address + '"'))).toContain('t="e"');
	}
	const reopened = await loadXlsx(bytes);
	verify(reopened);
	engine(reopened).recalculateAll();
	verify(reopened);
});
