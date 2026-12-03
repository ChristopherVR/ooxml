// Review > Check Accessibility: the workbook's accessibility findings, DOM-free. Each finding names
// its rule, its severity (error, warning or tip, the three sections of Excel's Accessibility pane)
// and where it is, so the UI can go to it and offer the fix. The wording is the UI's.
import { contrastRatio, WCAG_TEXT_CONTRAST } from '../../color/contrast';
import type { CellAddress, CellRange } from '../address';
import { forEachCell } from '../cells';
import { cellView } from '../layout/cell-view';
import type { Hyperlink, Workbook, Worksheet } from '../model';

export type AccessibilitySeverity = 'error' | 'warning' | 'tip';

export type AccessibilityRule =
	| 'missing-alt-text'
	| 'no-header-row'
	| 'merged-cells'
	| 'default-sheet-name'
	| 'low-contrast'
	| 'unclear-hyperlink'
	| 'hidden-sheet'
	| 'reading-order';

export type AccessibilityLocation =
	| { kind: 'sheet' }
	| { kind: 'cell'; at: CellAddress }
	| { kind: 'range'; range: CellRange }
	| { kind: 'drawing'; index: number }
	| { kind: 'table'; name: string; range: CellRange };

export interface AccessibilityIssue {
	rule: AccessibilityRule;
	severity: AccessibilitySeverity;
	sheet: number;
	sheetName: string;
	location: AccessibilityLocation;
	/** What the object is called (a drawing's name, a table's name, the offending text). */
	subject?: string;
}

export interface AccessibilityCheckOptions {
	/** Findings kept per rule and sheet (default 100); the rest are counted in `truncated`. */
	maxPerRule?: number;
	/** Cells scanned for contrast, merges and links in all (default 250000). */
	maxCells?: number;
}

export interface AccessibilityReport {
	issues: AccessibilityIssue[];
	/** A rule hit its limit on some sheet, or the cell scan stopped early. */
	truncated: boolean;
}

const DEFAULT_SHEET = /^(sheet|blad|feuil|hoja|tabelle|工作表)\s*\d+$/iu;
const UNCLEAR_LINK = /^(click here|here|link|read more|more|this|this link|click)$/iu;
const URL_TEXT = /^(https?:\/\/|www\.|mailto:)/iu;

const severityOf: Record<AccessibilityRule, AccessibilitySeverity> = {
	'missing-alt-text': 'error',
	'no-header-row': 'error',
	'merged-cells': 'warning',
	'default-sheet-name': 'warning',
	'low-contrast': 'warning',
	'unclear-hyperlink': 'warning',
	'hidden-sheet': 'tip',
	'reading-order': 'tip',
};

function drawingAlt(drawing: Worksheet['drawings'][number]): string | undefined | null {
	switch (drawing.kind) {
		case 'image':
		case 'chart':
		case 'ink':
			return drawing.description;
		case 'unsupported':
			// A shape the painter draws keeps its alt text on the shape; other frames (SmartArt, forms)
			// give none the model reads, so they are not reported as missing.
			return drawing.shape ? (drawing.shape.description ?? '') : null;
		default:
			return null;
	}
}

const hasLink = (links: readonly Hyperlink[], row: number, col: number) =>
	links.find(
		(l) =>
			row >= l.range.start.row &&
			row <= l.range.end.row &&
			col >= l.range.start.col &&
			col <= l.range.end.col,
	);

/** Scans the workbook for what Excel's Accessibility Checker reports (errors, warnings, tips). */
export function checkAccessibility(
	workbook: Workbook,
	options: AccessibilityCheckOptions = {},
): AccessibilityReport {
	const maxPerRule = options.maxPerRule ?? 100;
	let budget = options.maxCells ?? 250_000;
	const issues: AccessibilityIssue[] = [];
	let truncated = false;
	workbook.sheets.forEach((sheet, index) => {
		const counts = new Map<AccessibilityRule, number>();
		const add = (
			rule: AccessibilityRule,
			location: AccessibilityLocation,
			subject?: string,
		): void => {
			const n = counts.get(rule) ?? 0;
			if (n >= maxPerRule) {
				truncated = true;
				return;
			}
			counts.set(rule, n + 1);
			issues.push({
				rule,
				severity: severityOf[rule],
				sheet: index,
				sheetName: sheet.name,
				location,
				...(subject ? { subject } : {}),
			});
		};
		if (DEFAULT_SHEET.test(sheet.name.trim()))
			add('default-sheet-name', { kind: 'sheet' }, sheet.name);
		if (sheet.state !== 'visible') add('hidden-sheet', { kind: 'sheet' }, sheet.name);
		sheet.drawings.forEach((drawing, i) => {
			if ('hidden' in drawing && drawing.hidden) return;
			const alt = drawingAlt(drawing);
			if (alt !== null && !alt?.trim())
				add(
					'missing-alt-text',
					{ kind: 'drawing', index: i },
					'name' in drawing ? drawing.name : undefined,
				);
		});
		if (sheet.drawings.length > 1) add('reading-order', { kind: 'sheet' }, sheet.name);
		for (const table of sheet.tables)
			if (!table.headerRow)
				add('no-header-row', { kind: 'table', name: table.name, range: table.range }, table.name);
		for (const merge of sheet.merges) add('merged-cells', { kind: 'range', range: merge });
		if (budget <= 0) {
			truncated = true;
			return;
		}
		forEachCell(sheet, (cell, row, col) => {
			if (budget-- <= 0) {
				truncated = true;
				return;
			}
			if (typeof cell.value !== 'string' || !cell.value.trim()) return;
			const link = hasLink(sheet.hyperlinks, row, col);
			if (link) {
				const text = cell.value.trim();
				if (UNCLEAR_LINK.test(text) || URL_TEXT.test(text))
					add('unclear-hyperlink', { kind: 'cell', at: { row, col } }, text);
			}
			const view = cellView(workbook, index, row, col);
			const fill = view.fill && 'background' in view.fill ? view.fill.background : undefined;
			if (fill === undefined) return;
			const ratio = contrastRatio(view.font.color, fill);
			if (ratio !== undefined && ratio < WCAG_TEXT_CONTRAST)
				add('low-contrast', { kind: 'cell', at: { row, col } }, cell.value.slice(0, 40));
		});
	});
	return { issues, truncated };
}
