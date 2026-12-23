// Review > Check Accessibility: a document's accessibility findings, DOM-free. The rules are those
// Microsoft publishes for Word's Accessibility Checker; each finding names its rule, its severity
// (error, warning or tip) and where it is, so the UI can go to it and offer the fix. The wording is
// the UI's. The body, headers, footers, notes and text boxes are checked. The published rule on
// restricted access needs no finding: it is about rights management, and a rights-managed file is
// encrypted for its readers, so this editor cannot open one at all.
import { contrastRatio, WCAG_TEXT_CONTRAST } from '../color/contrast';
import type { ContentControl, ContentControlKind } from './content-control-model';
import { findStories, findStoryKey } from './find-stories';
import type { LayoutBlock, LayoutParagraph } from './layout/input';
import type { Block, DocumentModel, InlineImage, Paragraph, Table, TextRun } from './model';
import { displayedPageColor } from './page-background';
import { shapeColorCss } from './shape-svg';
import { headingLevel } from './table-of-contents';
import { DEFAULT_TABLE_LOOK } from './table-defaults';

export type AccessibilitySeverity = 'error' | 'warning' | 'tip';

export type AccessibilityRule =
	| 'missing-alt-text'
	| 'file-name-alt-text'
	| 'no-header-row'
	| 'untitled-content-control'
	| 'complex-table'
	| 'low-contrast'
	| 'no-headings';

/** Where a finding is in the paragraphs and tables that hold it. */
export type AccessibilityPlace =
	/** `index` counts the pictures, shapes and other objects of the paragraph from 0. */
	| { kind: 'drawing'; paragraphId: string; index: number }
	/** `paragraphId` is the first paragraph of the table's first cell. */
	| { kind: 'table'; tableId: string; paragraphId: string }
	| { kind: 'control'; paragraphId: string; controlId: string }
	/**
	 * `text` is the paragraph's hard-to-read text, `background` the colour behind it, and `offset`
	 * and `length` its place in the paragraph as the editor counts it (an object takes one place; a
	 * note's own number none).
	 */
	| {
			kind: 'text';
			paragraphId: string;
			text: string;
			offset: number;
			length: number;
			color: string;
			background: string;
	  };

export type AccessibilityLocation = {
	/** The header, footer or note it is in (`findStoryKey`); the body when absent. */
	story?: string;
} & (
	| { kind: 'document' }
	| AccessibilityPlace
	/**
	 * Inside a text box: the paragraph that holds the box, and its place as for a drawing. `inside`
	 * is the place in the box's own blocks, and absent for a box inside that box.
	 */
	| { kind: 'textBox'; paragraphId: string; index: number; inside?: AccessibilityPlace }
);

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
	'file-name-alt-text': 'error',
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
	!image.decorative &&
	!image.horizontalRule &&
	!image.watermark &&
	!image.pictureWatermark &&
	!image.textBoxText;

/** A picture file's name, which describes nothing. */
const PICTURE_FILE = /\.(?:png|jpe?g|jfif|gif|bmp|tiff?|svg|webp|heic|ico|emf|wmf)\b/iu;

/** What the layout engine lends the contrast rule; its entry loads when a check is asked for. */
export type AccessibilityLayout = Pick<
	typeof import('./layout'),
	'adaptDocumentModel' | 'sourceLengthOf'
>;

/** Text boxes inside text boxes are read this deep; Word itself does not nest them. */
const MAX_BOX_DEPTH = 4;

/** A note's blocks without its automatic number, as its editor shows them. */
function withoutNumber(blocks: readonly Block[]): readonly Block[] {
	const [first, ...rest] = blocks;
	return first?.type === 'paragraph' && first.runs[0]?.noteMark
		? [{ ...first, runs: first.runs.slice(1) }, ...rest]
		: blocks;
}

class Checker {
	readonly issues: AccessibilityIssue[] = [];
	truncated = false;
	headings = false;
	text = false;
	private readonly counts = new Map<AccessibilityRule, number>();
	private readonly controls = new Set<string>();
	private readonly page: string;
	/** The story being checked, and the text box of it, when it is not the body's own text. */
	private story: string | undefined;
	private box: { paragraphId: string; index: number } | undefined;
	private depth = 0;
	/** The colour of text that names none; unknown in a shape whose style names none either. */
	private ink: string | undefined = '#000000';

	constructor(
		private readonly model: DocumentModel,
		private readonly layout: AccessibilityLayout,
		private readonly maxPerRule: number,
	) {
		this.page = `#${displayedPageColor(model) ?? 'FFFFFF'}`;
	}

	add(
		rule: AccessibilityRule,
		location: AccessibilityPlace | { kind: 'document' },
		subject?: string,
	): void {
		const count = this.counts.get(rule) ?? 0;
		if (count >= this.maxPerRule) {
			this.truncated = true;
			return;
		}
		this.counts.set(rule, count + 1);
		this.issues.push({
			rule,
			severity: SEVERITY[rule],
			location: {
				...(this.box && location.kind !== 'document'
					? {
							kind: 'textBox',
							...this.box,
							...(this.depth === 1 && { inside: location }),
						}
					: location),
				...(this.story && { story: this.story }),
			},
			...(subject ? { subject } : {}),
		});
	}

	/** Whether `rule` can still list a finding, so that a full list needs no more work. */
	private open(rule: AccessibilityRule): boolean {
		return !this.truncated || (this.counts.get(rule) ?? 0) < this.maxPerRule;
	}

	private control(control: ContentControl | undefined, paragraph: Paragraph | undefined): void {
		const key = `${this.story ?? ''}/${control?.id}`;
		if (!control || !paragraph || this.controls.has(key)) return;
		this.controls.add(key);
		if (!FIELD_CONTROLS.has(control.kind) || control.alias?.trim()) return;
		this.add(
			'untitled-content-control',
			{ kind: 'control', paragraphId: paragraph.id, controlId: control.id },
			excerpt(control.tag?.trim() || paragraph.runs.map((run) => run.text).join('')),
		);
	}

	private paragraph(paragraph: Paragraph): void {
		const body = !this.story && !this.box;
		if (body) this.headings ||= headingLevel(paragraph, this.model.paragraphStyles) !== undefined;
		for (const control of paragraph.outerContentControls ?? []) this.control(control, paragraph);
		this.control(paragraph.contentControl, paragraph);
		let index = 0;
		for (const run of paragraph.runs) {
			for (const control of run.outerContentControls ?? []) this.control(control, paragraph);
			this.control(run.contentControl, paragraph);
			if (body) {
				this.text ||= Boolean(run.text.trim());
				// A table of contents organizes a document as headings do.
				this.headings ||= /^\s*TOC\b/iu.test(run.fieldCode ?? run.field?.instr ?? '');
			}
			if (!run.image) continue;
			const at = index++;
			if (!leaving(run)) this.drawing(run.image, paragraph.id, at);
		}
	}

	private drawing(image: InlineImage, paragraphId: string, index: number): void {
		const altText = image.altText?.trim();
		const location = { kind: 'drawing', paragraphId, index } as const;
		if (needsAltText(image)) {
			if (!altText)
				this.add('missing-alt-text', location, excerpt(image.drawingName ?? image.title ?? ''));
			else if (PICTURE_FILE.test(altText))
				this.add('file-name-alt-text', location, excerpt(altText));
		}
		const content = image.textBoxContent;
		if (!content?.blocks.length || this.depth >= MAX_BOX_DEPTH) return;
		const outer = this.box;
		this.box ??= { paragraphId, index };
		this.depth++;
		this.blocks(content.blocks);
		// Bent WordArt letters and text over an unknown fill have no colour to compare with.
		const fill = image.shape?.fill;
		const behind =
			fill?.kind === 'solid'
				? shapeColorCss(fill.color, this.model.theme)
				: image.textBoxEditable && !image.shape
					? '#FFFFFF'
					: undefined;
		if (!content.wordArt) {
			const { ink } = this;
			const { fontColor } = image.shape ?? {};
			this.ink = fontColor && shapeColorCss(fontColor, this.model.theme);
			this.storyContrast(content.blocks, behind);
			this.ink = ink;
		}
		this.depth--;
		this.box = outer;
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

	/** A header, a footer or a note. */
	part(story: string, blocks: readonly Block[]): void {
		this.story = story;
		this.blocks(blocks);
		this.storyContrast(blocks, this.page);
		this.story = undefined;
	}

	/** The contrast of blocks outside the body, laid out as a document of their own. */
	private storyContrast(blocks: readonly Block[], page: string | undefined): void {
		if (!this.open('low-contrast')) return;
		const { sections: _sections, endnotes: _endnotes, footnotes: _footnotes, ...rest } = this.model;
		this.documentContrast({ ...rest, blocks: [...blocks] }, page);
	}

	bodyContrast(): void {
		// The endnotes are stories of their own; without them the engine leaves them out of the body.
		const { endnotes: _endnotes, ...body } = this.model;
		this.documentContrast(body, this.page);
	}

	private documentContrast(model: DocumentModel, page: string | undefined): void {
		const input = this.layout.adaptDocumentModel(model, () => {}, { reviewDisplayMode: 'final' });
		for (const section of input.sections) this.contrast(section.blocks, undefined, page);
	}

	/** Text against what is behind it, both as the page shows them. */
	private contrast(
		blocks: readonly LayoutBlock[],
		behind: string | undefined,
		page: string | undefined,
	): void {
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
		page: string | undefined,
	): void {
		const found = new Map<
			string,
			{ text: string; offset: number; length: number; color: string; background: string }
		>();
		let end = 0;
		for (const run of paragraph.runs) {
			const offset = end;
			const length = run.synthetic ? 0 : this.layout.sourceLengthOf(run);
			end += length;
			if (run.hidden || run.marker || !run.text.trim()) continue;
			const shaded = run.background ?? paragraph.shading ?? behind;
			// Automatic text follows the page colour, which the document does not record.
			if (!run.color && !shaded) continue;
			const color = run.color ?? this.ink;
			const background = shaded ?? page;
			if (!color || !background) continue;
			const ratio = contrastRatio(color, background);
			if (ratio === undefined || ratio >= WCAG_TEXT_CONTRAST) continue;
			const key = `${color} ${background}`;
			const same = found.get(key);
			if (!same) found.set(key, { text: run.text, offset, length, color, background });
			else if (same.offset + same.length === offset) {
				same.text += run.text;
				same.length += length;
			}
		}
		for (const item of found.values())
			this.add(
				'low-contrast',
				{ kind: 'text', paragraphId: paragraph.id, ...item },
				excerpt(item.text),
			);
	}
}

/** Scans a document for what Word's Accessibility Checker is documented to report. */
export function checkAccessibility(
	model: DocumentModel,
	layout: AccessibilityLayout,
	options: AccessibilityCheckOptions = {},
): AccessibilityReport {
	const checker = new Checker(model, layout, Math.max(1, options.maxPerRule ?? 100));
	checker.blocks(model.blocks);
	checker.bodyContrast();
	for (const story of findStories(model))
		if ('blocks' in story)
			checker.part(
				findStoryKey(story),
				story.kind === 'header' || story.kind === 'footer'
					? story.blocks
					: withoutNumber(story.blocks),
			);
	if (checker.text && !checker.headings) checker.add('no-headings', { kind: 'document' });
	return { issues: checker.issues, truncated: checker.truncated };
}
