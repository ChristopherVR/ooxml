import { describe, expect, it } from 'vitest';
import type { Paragraph } from './model';
import { paragraphMarkRun } from './paragraph-mark';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const paragraph = (properties?: string): Paragraph => ({
	type: 'paragraph',
	id: 'p',
	runs: [{ text: 'Text' }],
	...(properties
		? { sourceParagraphPropertiesXml: `<w:pPr xmlns:w="${W}">${properties}</w:pPr>` }
		: {}),
});

describe('paragraphMarkRun', () => {
	it('has no formatting without a mark rPr', () => {
		expect(paragraphMarkRun(paragraph())).toEqual({ text: '' });
		expect(paragraphMarkRun(paragraph('<w:jc w:val="center"/>'))).toEqual({ text: '' });
	});

	it('reads the mark formatting the same way on every call', () => {
		const marked = paragraph(
			'<w:jc w:val="center"/><w:rPr><w:b/><w:vanish/><w:sz w:val="28"/></w:rPr>',
		);
		const first = paragraphMarkRun(marked);
		expect(first).toMatchObject({ text: '', bold: true, vanish: true, fontSize: 14 });
		// A caller changing its run does not change the next caller's.
		first.bold = false;
		const again = paragraphMarkRun({ ...marked, id: 'q' });
		expect(again).not.toBe(first);
		expect(again).toMatchObject({ bold: true, vanish: true, fontSize: 14 });
		expect(paragraphMarkRun(paragraph('<w:rPr><w:i/></w:rPr>'))).toEqual({
			text: '',
			italic: true,
		});
	});
});
