// A date copied between a 1900 and a 1904 workbook keeps its calendar date.
import { describe, expect, it } from 'vitest';
import { parseAddress, parseRange } from '../address';
import { getCell } from '../cells';
import { displayText } from '../display-text';
import { createWorkbook } from '../workbook';
import { parseHtmlTable } from './clipboard-html-parse';
import { createEditSession } from './session';
import { defaultCellStyle } from '../workbook';
import type { Workbook } from '../model';

// 1/15/2024 is serial 45306 in the 1900 system and 43844 in the 1904 system (1,462 days apart).
const JAN_1900 = 45306;
const JAN_1904 = 43844;

const R = (ref: string) => parseRange(ref)!;
const at = (ref: string) => parseAddress(ref)!;

function book(
	date1904: boolean,
	value: number,
	numFmt: string,
): ReturnType<typeof createEditSession> {
	const wb = createWorkbook();
	wb.date1904 = date1904;
	const s = createEditSession(wb, { recalc: false });
	s.setCellValue(0, 0, 0, value);
	s.applyStyle(0, [R('A1')], { numFmt });
	return s;
}
const valueAt = (wb: Workbook, ref: string) =>
	getCell(wb.sheets[0]!, at(ref).row, at(ref).col)?.value;

describe('clipboard payload across date systems', () => {
	it('1900 to 1904 keeps the calendar date', () => {
		const src = book(false, JAN_1900, 'm/d/yyyy');
		const dst = createEditSession(Object.assign(createWorkbook(), { date1904: true }), {
			recalc: false,
		});
		dst.paste(0, at('B2'), src.copy(0, R('A1')));
		expect(valueAt(dst.workbook, 'B2')).toBe(JAN_1904);
	});

	it('1904 to 1900 keeps the calendar date', () => {
		const src = book(true, JAN_1904, 'm/d/yyyy');
		const dst = createEditSession(createWorkbook(), { recalc: false });
		dst.paste(0, at('B2'), src.copy(0, R('A1')));
		expect(valueAt(dst.workbook, 'B2')).toBe(JAN_1900);
	});

	it('the same system is unchanged', () => {
		const src = book(true, JAN_1904, 'm/d/yyyy');
		const dst = createEditSession(Object.assign(createWorkbook(), { date1904: true }), {
			recalc: false,
		});
		dst.paste(0, at('B2'), src.copy(0, R('A1')));
		expect(valueAt(dst.workbook, 'B2')).toBe(JAN_1904);
	});

	it('a General number is not shifted', () => {
		const src = book(false, JAN_1900, 'General');
		const dst = createEditSession(Object.assign(createWorkbook(), { date1904: true }), {
			recalc: false,
		});
		dst.paste(0, at('B2'), src.copy(0, R('A1')));
		expect(valueAt(dst.workbook, 'B2')).toBe(JAN_1900);
	});

	it('a time-only number is not shifted', () => {
		const src = book(false, 0.5, 'h:mm');
		const dst = createEditSession(Object.assign(createWorkbook(), { date1904: true }), {
			recalc: false,
		});
		dst.paste(0, at('B2'), src.copy(0, R('A1')));
		expect(valueAt(dst.workbook, 'B2')).toBe(0.5);
	});

	it('a time of day under a date-time format moves from 1904 to 1900 with its date', () => {
		const src = book(true, 0.5, 'm/d/yyyy h:mm');
		const dst = createEditSession(createWorkbook(), { recalc: false });
		dst.paste(0, at('B2'), src.copy(0, R('A1')));
		expect(valueAt(dst.workbook, 'B2')).toBe(1462.5);
	});

	it('a date that does not exist in the 1904 system is pasted as its text', () => {
		const src = book(false, 100, 'm/d/yyyy');
		const dst = createEditSession(Object.assign(createWorkbook(), { date1904: true }), {
			recalc: false,
		});
		dst.paste(0, at('B2'), src.copy(0, R('A1')));
		expect(valueAt(dst.workbook, 'B2')).toBe('4/9/1900');
	});

	it('serial 1 (1/1/1900) has no 1904 date, so it is pasted as its text', () => {
		const src = book(false, 1, 'm/d/yyyy');
		const dst = createEditSession(Object.assign(createWorkbook(), { date1904: true }), {
			recalc: false,
		});
		dst.paste(0, at('B2'), src.copy(0, R('A1')));
		expect(valueAt(dst.workbook, 'B2')).toBe('1/1/1900');
	});

	it('a negative 1900 serial is not kept as a number when pasted into 1904', () => {
		const src = book(false, -5, 'm/d/yyyy h:mm');
		const dst = createEditSession(Object.assign(createWorkbook(), { date1904: true }), {
			recalc: false,
		});
		dst.paste(0, at('B2'), src.copy(0, R('A1')));
		expect(typeof valueAt(dst.workbook, 'B2')).not.toBe('number');
	});

	it('does not change the payload, so a second paste converts again', () => {
		const src = book(false, JAN_1900, 'm/d/yyyy');
		const payload = src.copy(0, R('A1'));
		const dst = createEditSession(Object.assign(createWorkbook(), { date1904: true }), {
			recalc: false,
		});
		dst.paste(0, at('B2'), payload);
		dst.paste(0, at('B3'), payload);
		expect(valueAt(dst.workbook, 'B2')).toBe(JAN_1904);
		expect(valueAt(dst.workbook, 'B3')).toBe(JAN_1904);
		expect(payload.cells.data[0]?.[0]?.value).toBe(JAN_1900);
	});
});

describe('clipboard HTML across date systems', () => {
	const html = (date1904: boolean, value: number) => {
		const src = book(date1904, value, 'm/d/yyyy');
		const payload = src.copy(0, R('A1'));
		return payload.html;
	};

	it('carries the source date system and converts on parse', () => {
		const out = parseHtmlTable(html(false, JAN_1900), defaultCellStyle(), { date1904: true });
		expect(out?.data[0]?.[0]?.value).toBe(JAN_1904);
	});

	it('1904 to 1900 converts on parse', () => {
		const out = parseHtmlTable(html(true, JAN_1904), defaultCellStyle(), { date1904: false });
		expect(out?.data[0]?.[0]?.value).toBe(JAN_1900);
	});

	it('HTML with no marker (Excel, Sheets) is read as before', () => {
		const out = parseHtmlTable(
			'<table><tr><td x:num="45306">1/15/2024</td></tr></table>',
			defaultCellStyle(),
			{ date1904: true },
		);
		expect(out?.data[0]?.[0]?.value).toBe(45306);
	});

	it('a General number in HTML is not shifted', () => {
		const out = parseHtmlTable(
			html(false, JAN_1900).replace('m/d/yyyy', 'General'),
			defaultCellStyle(),
			{
				date1904: true,
			},
		);
		expect(out?.data[0]?.[0]?.value).toBe(JAN_1900);
	});
});

describe.each([
	[0, 'm/d/yyyy', '1/0/1900'],
	[0.5, 'm/d/yyyy', '1/0/1900'],
	[0.5, 'm/d/yyyy h:mm', '1/0/1900 12:00'],
	[0.5, 'h:mm', '12:00'],
] as const)('the zero-day range, serial %s under %s', (serial, format, shown) => {
	it.each(['internal', 'HTML'] as const)('keeps the displayed value by %s paste', (route) => {
		const src = book(false, serial, format);
		const srcCell = getCell(src.workbook.sheets[0]!, 0, 0);
		expect(displayText(src.workbook, srcCell)).toBe(shown);
		const payload = src.copy(0, R('A1'));
		const dst = createEditSession(Object.assign(createWorkbook(), { date1904: true }), {
			recalc: false,
		});
		dst.paste(0, at('B2'), route === 'HTML' ? payload.html : payload);
		const dstCell = getCell(dst.workbook.sheets[0]!, 1, 1);
		expect(dstCell?.value).toBe(format === 'h:mm' ? serial : shown);
		expect(displayText(dst.workbook, dstCell)).toBe(shown);
	});
});
