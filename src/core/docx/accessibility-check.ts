// Review > Check Accessibility: a document's accessibility findings, DOM-free. The rules are those
// Microsoft publishes for Word's Accessibility Checker; each finding names its rule, its severity
// (error, warning or tip) and where it is, so the UI can go to it and offer the fix. The wording is
// the UI's. The body is checked, not headers, footers, notes or the text inside text boxes.
import { contrastRatio, WCAG_TEXT_CONTRAST } from '../color/contrast';
import type { ContentControl, ContentControlKind } from './content-control-model';
import { adaptDocumentModel } from './layout/adapter';
import type { LayoutBlock, LayoutParagraph } from './layout/input';
import type { Block, DocumentModel, InlineImage, Paragraph, Table, TextRun } from './model';
import { displayedPageColor } from './page-background';
import { headingLevel } from './table-of-contents';
import { DEFAULT_TABLE_LOOK } from './table-defaults';

export type AccessibilitySeverity = 'error' | 'warning' | 'tip';

export type AccessibilityRule =
	| 'missing-alt-text'
	| 'no-header-row'
	| 'untitled-content-control'
	| 'complex-table'
	| 'low-contrast'
	| 'no-headings';

export type AccessibilityLocation =
	| { kind: 'document' }
	/** `index` counts the pictures, shapes and other objects of the paragraph from 0. */
	| { kind: 'drawing'; paragraphId: string; index: number }
	/** `paragraphId` is the first paragraph of the table's first cell. */
	| { kind: 'table'; tableId: string; paragraphId: string }
	| { kind: 'control'; paragraphId: string; controlId: string }
	/** `text` is the paragraph's hard-to-read text; `background` the colour behind it. */
	| { kind: 'text'; paragraphId: string; text: string; color: string; background: string };

export interface AccessibilityIssue {
	rule: AccessibilityRule;
	severity: AccessibilitySeverity;
	location: AccessibilityLocation;
	/** What the object is called, or the start of the text it is about. */
	subject?: string;
}

export interface AccessibilityCheckOptions {
	/** Findings kept per rule (default 100); `truncated` says when a rule had more. */
	maxPerRule?: number;
}

export interface AccessibilityReport {
	issues: AccessibilityIssue[];
	truncated: boolean;
}

const SEVERITY: Record<AccessibilityRule, AccessibilitySeverity> = {
	'missing-alt-text': 'error',
	'no-header-row': 'error',
	'untitled-content-control': 'error',
	'complex-table': 'warning',
	'low-contrast': 'warning',
	'no-headings': 'tip',
};

/** The controls a reader fills in; the others wrap generated content or group other controls. */
const FIELD_CONTROLS: ReadonlySet<ContentControlKind> = new Set([
	'richText',
	'text',
	'checkbox',
	'dropDownList',
	'comboBox',
	'date',
	'picture',
	'repeatingSection',
]);

const SUBJECT_LENGTH = 60;
const excerpt = (text: string) => {
	const line = text.replaceAll(/\s+/gu, ' ').trim();
	const chars = Array.from(line.slice(0, SUBJECT_LENGTH * 2));
	return chars.length > SUBJECT_LENGTH ? `${chars.slice(0, SUBJECT_LENGTH).join('')}…` : line;
};

const leaving = (run: TextRun) =>
	run.revision?.kind === 'delete' || run.revision?.kind === 'moveFrom';

/** Objects a reader needs described; a text box is read through its text, a rule is decoration. */
const needsAltText = (image: InlineImage) =>
	!image.altText?.trim() &&
	!image.decorative &&
	!image.horizontalRule &&
	!image.watermark &&
	!image.pictureWatermark &&
	!image.textBoxText;

class Checker {
	readonly issues: AccessibilityIssue[] = [];
	truncated = false;
	headings = false;
	text = false;
	private readonly counts = new Map<AccessibilityRule, number>();
	private readonly controls = new Set<string>();

	constructor(
		private readonly model: DocumentModel,
		private readonly maxPerRule: number,
	) {}

	add(rule: AccessibilityRule, location: AccessibilityLocation, subject?: string): void {
		const count = this.counts.get(rule) ?? 0;
		if (count >= this.maxPerRule) {
			this.truncated = true;
			return;
		}
		this.counts.set(rule, count + 1);
		this.issues.push({
			rule,
			severity: SEVERITY[rule],
			location,
			...(subject ? { subject } : {}),
		});
	}

	private control(control: ContentControl | undefined, paragraph: Paragraph | undefined): void {
		if (!control || !paragraph || this.controls.has(control.id)) return;
		this.controls.add(control.id);
		if (!FIELD_CONTROLS.has(control.kind) || control.alias?.trim()) return;
		this.add(
			'untitled-content-control',
			{ kind: 'control', paragraphId: paragraph.id, controlId: control.id },
			excerpt(control.tag?.trim() || paragraph.runs.map((run) => run.text).join('')),
		);
	}

	private paragraph(paragraph: Paragraph): void {
		this.headings ||= headingLevel(paragraph, this.model.paragraphStyles) !== undefined;
		for (const control of paragraph.outerContentControls ?? []) this.control(control, paragraph);
		this.control(paragraph.contentControl, paragraph);
		let index = 0;
		for (const run of paragraph.runs) {
			for (const control of run.outerContentControls ?? []) this.control(control, paragraph);
			this.control(run.contentControl, paragraph);
			this.text ||= Boolean(run.text.trim());
			if (!run.image) continue;
			const at = index++;
			if (!leaving(run) && needsAltText(run.image))
				this.add(
					'missing-alt-text',
					{ kind: 'drawing', paragraphId: paragraph.id, index: at },
					excerpt(run.image.drawingName ?? run.image.title ?? ''),
				);
		}
	}

	private table(table: Table): void {
		const first = table.rows[0]?.[0]?.paragraphs[0];
		if (first) {
			const location = { kind: 'table', tableId: table.id, paragraphId: first.id } as const;
			const subject = excerpt(
				(table.rows[0] ?? [])
					.flatMap((cell) => cell.paragraphs.flatMap((item) => item.runs.map((run) => run.text)))
					.join(' '),
			);
			// Either Word setting names the first row as the header.
			if (!(table.look ?? DEFAULT_TABLE_LOOK).firstRow && !table.rowProperties?.[0]?.header)
				this.add('no-header-row', location, subject);
			const complex = table.rows.some((row) =>
				row.some(
					(cell) => (cell.gridSpan ?? 1) > 1 || cell.verticalMerge || cell.nestedTables?.length,
				),
			);
			if (complex) this.add('complex-table', location, subject);
		}
		for (const control of table.outerContentControls ?? []) this.control(control, first);
		this.control(table.contentControl, first);
		table.rows.forEach((row, index) => {
			const properties = table.rowProperties?.[index];
			const start = row[0]?.paragraphs[0];
			for (const control of properties?.outerContentControls ?? []) this.control(control, start);
			this.control(properties?.contentControl, start);
			for (const cell of row) {
				this.control(cell.contentControl, cell.paragraphs[0]);
				// `paragraphs` are the cell's current ones; the source blocks only add nested tables.
				for (const paragraph of cell.paragraphs) this.paragraph(paragraph);
				for (const block of cell.sourceBlocks ?? []) if (block.type === 'table') this.table(block);
			}
		});
	}

	blocks(blocks: readonly Block[]): void {
		for (const block of blocks)
			if (block.type === 'table') this.table(block);
			else this.paragraph(block);
	}

	/** Text against what is behind it, both as the page shows them. */
	contrast(blocks: readonly LayoutBlock[], behind: string | undefined, page: string): void {
		for (const block of blocks)
			if (block.kind === 'table')
				for (const row of block.rows)
					for (const cell of row.cells)
						this.contrast(cell.blocks ?? cell.paragraphs, cell.shading ?? behind, page);
			else this.paragraphContrast(block, behind, page);
	}

	private paragraphContrast(
		paragraph: LayoutParagraph,
		behind: string | undefined,
		page: string,
	): void {
		const found = new Map<string, { text: string; color: string; background: string }>();
		for (const run of paragraph.runs) {
			if (run.hidden || run.marker || !run.text.trim()) continue;
			const shaded = run.background ?? paragraph.shading ?? behind;
			// Automatic text follows the page colour, which the document does not record.
			if (!run.color && !shaded) continue;
			const color = run.color ?? '#000000';
			const background = shaded ?? page;
			const ratio = contrastRatio(color, background);
			if (ratio === undefined || ratio >= WCAG_TEXT_CONTRAST) continue;
			const key = `${color} ${background}`;
			const same = found.get(key);
			if (!same) found.set(key, { text: run.text, color, background });
		}
		for (const item of found.values())
			this.add(
				'low-contrast',
				{ kind: 'text', paragraphId: paragraph.id, ...item },
				excerpt(item.text),
			);
	}
}

/** Scans a document's body for what Word's Accessibility Checker is documented to report. */
export function checkAccessibility(
	model: DocumentModel,
	options: AccessibilityCheckOptions = {},
): AccessibilityReport {
	const checker = new Checker(model, Math.max(1, options.maxPerRule ?? 100));
	checker.blocks(model.blocks);
	const page = `#${displayedPageColor(model) ?? 'FFFFFF'}`;
	const input = adaptDocumentModel(model, () => {}, { reviewDisplayMode: 'final' });
	for (const section of input.sections) checker.contrast(section.blocks, undefined, page);
	if (checker.text && !checker.headings) checker.add('no-headings', { kind: 'document' });
	return { issues: checker.issues, truncated: checker.truncated };
}
