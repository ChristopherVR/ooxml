import { parseFragment } from 'parse5';
import { describe, expect, it } from 'vitest';

import { clipboardRichText } from './clipboard-rich';

describe('rich clipboard hyperlinks', () => {
	it('keeps an ordinary link and its display text intact through HTML parsing', () => {
		const hyperlink = 'https://example.com/search?region=QLD&name=North%20Brisbane';
		const text = 'Search <North Brisbane> & surrounds';
		const rich = clipboardRichText([{ text, style: { hyperlink } }]);

		expect(rich?.html).toContain('region=QLD&amp;name=');
		const [container] = parseFragment(rich?.html ?? '').childNodes;
		expect(container).toMatchObject({
			nodeName: 'div',
			childNodes: [
				{
					nodeName: 'a',
					attrs: [{ name: 'href', value: hyperlink }],
					childNodes: [{ nodeName: '#text', value: text }],
				},
			],
		});
		expect(rich?.rtf).toContain('HYPERLINK "' + hyperlink + '"');
	});

	it('keeps labels for links outside the clipboard format policy', () => {
		const text = 'Quarterly report';
		const rich = clipboardRichText([
			{ text, style: { hyperlink: 'ftp://example.com/report.pdf', bold: true } },
		]);

		expect(rich?.html).toContain('<span style="font-weight:bold">Quarterly report</span>');
		expect(rich?.html).not.toContain('<a ');
		expect(rich?.rtf).not.toContain('HYPERLINK');
		expect(rich?.rtf).toContain('Quarterly report');
	});
});
