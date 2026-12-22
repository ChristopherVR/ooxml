import { describe, expect, it } from 'vitest';
import { formatTypedFormText } from './form-fill-values';

const typed = (format: string, text: string, locale = 'en-US') =>
	formatTypedFormText({ type: 'date', format }, text, locale);

describe('typed dates and times in a legacy text field', () => {
	it('formats a date in the order of its picture', () => {
		expect(typed('MMMM d, yyyy', '2/3/2026')).toBe('February 3, 2026');
		expect(typed('dd-MM-yyyy', '3/2/2026')).toBe('03-02-2026');
		expect(typed('yyyy-MM-dd', '2026-02-03')).toBeUndefined();
	});

	it('formats a time, and a date with a time', () => {
		expect(typed('HH:mm', '1:05 pm')).toBe('13:05');
		expect(typed('HH:mm:ss', '9:05')).toBe('09:05:00');
		expect(typed('yyyy-MM-dd HH:mm', '2026/2/3 9:05')).toBe('2026-02-03 09:05');
		expect(typed("yyyy-MM-dd 'at' HH:mm", '2026-02-03  12:30 AM')).toBe('2026-02-03 at 00:30');
	});

	it('leaves text whose parts are not those of the picture', () => {
		for (const [format, text] of [
			['HH:mm', '2026-02-03'],
			['yyyy-MM-dd', '2026-02-03 9:05'],
			['yyyy-MM-dd HH:mm', '2026/2/3'],
			// Rewriting these would lose what was typed.
			['HH:mm', '9:05:30'],
			['HH:mm', '25:00'],
			['HH:mm', '13:00 pm'],
			['MMMM yyyy', '2026/2/3'],
			['yyyy-MM-dd q', '2026/2/3'],
			['yyyy-MM-dd HH:mm', ' '.repeat(100_000) + 'x'],
		] as const)
			expect(typed(format, text), `${format} ${text.slice(0, 20)}`).toBeUndefined();
	});
});
