import { describe, expect, it } from 'vitest';
import { openPdf } from './index';
import { xrefStreamPdf } from './test-support/xref-stream-pdf';
import { readXref } from './xref';

describe('cross-reference streams that declare entries they do not hold', () => {
	it.each([
		['rows of zero width', '0 0 0', '0 50000000'],
		['negative widths', '-5 10 -5', '0 50000000'],
		['fractional widths', '1.5 1 1', '0 50000000'],
		['widths past eight bytes', '1 9 1', '0 50000000'],
	])('ignores a stream with %s, reading the file as damaged', async (_name, widths, index) => {
		const bytes = xrefStreamPdf(widths, index);
		// The damaged-file scan finds the three objects in the text; nothing the stream declares.
		expect(readXref(bytes).entries.size).toBe(3);
		expect((await openPdf(bytes)).pageCount).toBe(0);
	});

	it('skips a negative, fractional or non-numeric subsection without reading rows for it', () => {
		const bytes = xrefStreamPdf('1 1 1', '-4 7 0.5 2 /Name 3');
		expect(readXref(bytes).entries.size).toBe(0);
	});
});
