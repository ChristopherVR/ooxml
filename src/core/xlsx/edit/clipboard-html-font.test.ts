import { describe, expect, it } from 'vitest';
import { cssFontFamily } from '../../text/css-font-family';
import { cssFamilyName, toHtml } from './clipboard-html';
import { parseHtmlTable } from './clipboard-html-parse';
import { createEditSession } from './session';
import { styleAt } from '../styles';
import { createWorkbook } from '../workbook';

const htmlWithFont = (name: string): string => {
	const workbook = createWorkbook({ sheets: ['S'] });
	const session = createEditSession(workbook, { autoRowHeight: false });
	session.setRangeValues(0, { row: 0, col: 0 }, [['x']]);
	session.applyStyle(0, [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }], {
		font: { name },
	});
	const cell = { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } };
	return toHtml(session.copy(0, cell).cells, workbook.theme);
};

describe('a font name in clipboard HTML', () => {
	it('stays a plain name when it is plain words', () => {
		expect(htmlWithFont('Segoe UI Light')).toContain('font-family:Segoe UI Light');
		expect(cssFamilyName('Calibri')).toBe('Calibri');
	});

	it('cannot add a declaration such as a remote background', () => {
		const html = htmlWithFont('Arial;background:url(https://tracker.test/p.gif)');
		const style = /style="([^"]*)"/u.exec(html)?.[1] ?? '';
		expect(style.replace(/&quot;[^&]*&quot;/gu, '')).not.toMatch(/url\(|background/u);
	});

	it('survives a copy and paste of a quoted name', () => {
		const html = htmlWithFont('Ünï 9 Font');
		const parsed = parseHtmlTable(html, styleAt(createWorkbook(), 0));
		expect(parsed?.data[0]?.[0]?.style?.font.name).toBe('Ünï 9 Font');
	});

	it('quotes a name with a word that starts with a digit, which is not a CSS identifier', () => {
		expect(cssFamilyName('Source Sans 3')).toBe('"Source Sans 3"');
		expect(cssFamilyName('Ünï 9 Font')).toBe('"Ünï 9 Font"');
		expect(cssFamilyName("Kid's Font")).toBe('"Kid\'s Font"');
		expect(cssFamilyName('inherit')).toBe('"inherit"');
	});

	it('drops line breaks and angle brackets from a quoted name', () => {
		expect(cssFamilyName('A\n;b</style>')).toBe('"A;b/style"');
		expect(cssFamilyName('\n')).toBeUndefined();
	});
});

describe('the shared workbook font stack', () => {
	it('keeps a line break from ending the quoted family', () => {
		const css = cssFontFamily('A\n;background:url(https://tracker.test/p)');
		expect(css.startsWith('"A;background:url(https://tracker.test/p)", ')).toBe(true);
		expect(css).not.toMatch(/[\r\n]/u);
	});
});
