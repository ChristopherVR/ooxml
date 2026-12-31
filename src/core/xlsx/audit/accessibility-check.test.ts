import { expect, it } from 'vitest';
import { createEditSession } from '../edit/session';
import { createWorkbook } from '../workbook';
import { checkAccessibility } from './accessibility-check';

it('reports errors, warnings and tips with locations', () => {
	const workbook = createWorkbook({ sheets: ['Sheet1', 'Budget'] });
	const session = createEditSession(workbook);
	session.setCellInput(0, 0, 0, 'Name');
	session.setCellInput(0, 1, 0, 'x');
	session.createTable(0, { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } }, false);
	workbook.sheets[0]!.tables[0]!.headerRow = false;
	session.merge(0, { start: { row: 3, col: 0 }, end: { row: 3, col: 1 } }, 'merge');
	session.setCellInput(1, 0, 0, 'pale');
	session.applyStyle(1, [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }], {
		font: { color: { rgb: 'FFDDDDDD' } },
		fill: { type: 'pattern', pattern: 'solid', fgColor: { rgb: 'FFFFFFFF' } },
	});
	workbook.sheets[1]!.state = 'hidden';
	const rules = checkAccessibility(workbook).issues.map(
		(i) => `${i.sheet}:${i.rule}:${i.severity}`,
	);
	expect(rules).toContain('0:default-sheet-name:warning');
	expect(rules).toContain('0:no-header-row:error');
	expect(rules).toContain('0:merged-cells:warning');
	expect(rules).toContain('1:hidden-sheet:tip');
	expect(rules).toContain('1:low-contrast:warning');
});

it('caps findings per rule and flags truncation', () => {
	const workbook = createWorkbook({ sheets: ['Data'] });
	const session = createEditSession(workbook);
	for (let r = 0; r < 5; r++)
		session.merge(0, { start: { row: r, col: 0 }, end: { row: r, col: 1 } }, 'merge');
	const report = checkAccessibility(workbook, { maxPerRule: 2 });
	expect(report.issues).toHaveLength(2);
	expect(report.truncated).toBe(true);
});

it('reports pale text on the default white background', () => {
	const workbook = createWorkbook({ sheets: ['Data'] });
	const session = createEditSession(workbook);
	session.setCellInput(0, 0, 0, 'faint');
	session.applyStyle(0, [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }], {
		font: { color: { rgb: 'FFEEEEEE' } },
	});
	session.setCellInput(0, 1, 0, 'plain');
	const rules = checkAccessibility(workbook).issues.filter((i) => i.rule === 'low-contrast');
	expect(rules.map((i) => i.subject)).toEqual(['faint']);
});

it('flags unclear link text from indexed hyperlinks', () => {
	const workbook = createWorkbook({ sheets: ['Data'] });
	const session = createEditSession(workbook);
	session.setCellInput(0, 0, 0, 'click here');
	session.setCellInput(0, 1, 0, 'Annual report');
	session.setHyperlink(
		0,
		{ start: { row: 0, col: 0 }, end: { row: 1, col: 0 } },
		{
			target: 'https://example.com/',
		},
	);
	const found = checkAccessibility(workbook).issues.filter((i) => i.rule === 'unclear-hyperlink');
	expect(found.map((i) => i.subject)).toEqual(['click here']);
});

it('does not hold the default name of an empty sheet against a workbook', () => {
	const workbook = createWorkbook({ sheets: ['Sheet1'] });
	expect(checkAccessibility(workbook).issues).toEqual([]);
	createEditSession(workbook).setCellInput(0, 0, 0, 'Total');
	expect(checkAccessibility(workbook).issues.map(({ rule }) => rule)).toEqual([
		'default-sheet-name',
	]);
	const noted = createWorkbook({ sheets: ['Sheet1'] });
	createEditSession(noted).setComment(0, { row: 1, col: 1 }, 'Source', 'Ben');
	expect(checkAccessibility(noted).issues.map(({ rule }) => rule)).toEqual(['default-sheet-name']);
});
