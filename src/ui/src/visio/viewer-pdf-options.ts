import type { VisioDocument } from 'ooxml-core/visio';
import type { PdfExportOptions, PdfExportResult } from './viewer-pdf';

/** What the Export page asks of the PDF: Visio's Publish options "Page range" and PDF/A. */
export type PdfRangeChoice = { pdfA?: true } & (
	| { scope: 'all' }
	| { scope: 'current' }
	| { scope: 'range'; from: number; to: number }
);

type PdfRangeField = 'from' | 'to';
type PdfChoiceResult = { choice: PdfRangeChoice } | { invalid: PdfRangeField };

/** The result summary the Export page shows after a PDF is made. */
export type PdfReportSummary = Pick<
	PdfExportResult,
	'pages' | 'embeddedFonts' | 'refusedFonts' | 'pdfA'
>;

const el = <K extends keyof HTMLElementTagNameMap>(
	doc: Document,
	tag: K,
	className?: string,
	text?: string,
): HTMLElementTagNameMap[K] => {
	const node = doc.createElement(tag);
	if (className) node.className = className;
	if (text !== undefined) node.textContent = text;
	return node;
};

/** The "Publish options" panel: a page range, and the report of the last export. */
export function pdfOptionsPanel(doc: Document): HTMLElement {
	const panel = el(doc, 'section', 'pdf-options');
	panel.setAttribute('aria-labelledby', 'pdf-options-title');
	const title = el(doc, 'h2', 'backstage-subheading', 'PDF options');
	title.id = 'pdf-options-title';
	const scope = el(doc, 'label', 'pdf-field');
	const select = el(doc, 'select');
	select.dataset.pdfScope = '';
	for (const [value, label] of [
		['all', 'All pages'],
		['current', 'Current page'],
		['range', 'Page range'],
	] as const) {
		const option = el(doc, 'option', '', label);
		option.value = value;
		select.append(option);
	}
	scope.append(el(doc, 'span', '', 'Pages'), select);
	const range = el(doc, 'div', 'pdf-range');
	range.dataset.pdfRange = '';
	range.hidden = true;
	for (const [key, label] of [
		['from', 'From'],
		['to', 'To'],
	] as const) {
		const field = el(doc, 'label', 'pdf-field');
		const input = el(doc, 'input');
		input.type = 'number';
		input.min = '1';
		input.step = '1';
		input.value = '1';
		input.dataset[key === 'from' ? 'pdfFrom' : 'pdfTo'] = '';
		field.append(el(doc, 'span', '', label), input);
		range.append(field);
	}
	select.addEventListener('change', () => {
		range.hidden = select.value !== 'range';
		showPdfRangeError(panel);
	});
	range.addEventListener('input', () => showPdfRangeError(panel));
	const error = el(
		doc,
		'p',
		'pdf-range-error',
		'Enter whole page numbers within the drawing, with From no greater than To.',
	);
	error.id = 'pdf-range-error';
	error.setAttribute('role', 'alert');
	error.hidden = true;
	const archive = el(doc, 'label', 'pdf-check');
	const archiveBox = el(doc, 'input');
	archiveBox.type = 'checkbox';
	archiveBox.dataset.pdfArchive = '';
	const archiveNote = el(
		doc,
		'p',
		'pdf-note',
		'For long-term archiving (ISO 19005-2). Every font is embedded, so a page whose text no supplied font covers is saved as a picture.',
	);
	archiveNote.id = 'pdf-archive-note';
	archiveBox.setAttribute('aria-describedby', archiveNote.id);
	archive.append(archiveBox, el(doc, 'span', '', 'PDF/A compliant'));
	const report = el(doc, 'div', 'pdf-report');
	report.dataset.pdfReport = '';
	report.setAttribute('role', 'status');
	report.hidden = true;
	panel.append(title, scope, range, error, archive, archiveNote, report);
	return panel;
}

function pdfRangeField(root: ParentNode, field: PdfRangeField): HTMLInputElement | null {
	return root.querySelector<HTMLInputElement>(`[data-pdf-${field}]`);
}

/** Report an invalid range without replacing the values the user entered. */
export function showPdfRangeError(root: ParentNode, field?: PdfRangeField): void {
	const error = root.querySelector<HTMLElement>('.pdf-range-error');
	if (!error) return;
	error.hidden = field === undefined;
	for (const name of ['from', 'to'] as const) {
		const input = pdfRangeField(root, name);
		if (!input) continue;
		if (field === name) {
			input.setAttribute('aria-invalid', 'true');
			input.setAttribute('aria-describedby', error.id);
			input.focus();
		} else {
			input.removeAttribute('aria-invalid');
			input.removeAttribute('aria-describedby');
		}
	}
}

/** Read the exact foreground page range the user requested, or identify the first bad field. */
export function readPdfChoice(root: ParentNode, pageCount: number): PdfChoiceResult {
	const scope = root.querySelector<HTMLSelectElement>('[data-pdf-scope]')?.value;
	const archive = root.querySelector<HTMLInputElement>('[data-pdf-archive]')?.checked
		? { pdfA: true as const }
		: {};
	if (scope === 'current') return { choice: { scope, ...archive } };
	if (scope !== 'range') return { choice: { scope: 'all', ...archive } };
	const from = pdfRangeField(root, 'from')?.valueAsNumber ?? NaN;
	if (!Number.isInteger(from) || from < 1 || from > pageCount) return { invalid: 'from' };
	const to = pdfRangeField(root, 'to')?.valueAsNumber ?? NaN;
	if (!Number.isInteger(to) || to < from || to > pageCount) return { invalid: 'to' };
	return { choice: { scope, from, to, ...archive } };
}

/** Update the range limit without replacing incomplete edits. */
export function syncPdfPanel(root: ParentNode, model: VisioDocument | null | undefined): void {
	const count = model ? model.pages.filter((page) => !page.isBackground).length : 0;
	for (const field of ['from', 'to'] as const) {
		const input = pdfRangeField(root, field);
		if (input) input.max = String(Math.max(1, count));
	}
}

/** The PDF export options for a choice (the current page is `pageIndex`). */
export function pdfOptionsFor(choice: PdfRangeChoice, pageIndex: number): PdfExportOptions {
	const archive = choice.pdfA ? { pdfA: true } : {};
	if (choice.scope === 'current') return { scope: 'current', pageIndex, ...archive };
	if (choice.scope === 'range') return { from: choice.from, to: choice.to, ...archive };
	return archive;
}

/** Lines of the report: whether the file is PDF/A, how each page was drawn and what it lost. */
export function pdfReportLines(summary: PdfReportSummary): string[] {
	const lines: string[] = [];
	if (summary.pdfA?.conformant) lines.push('Saved as PDF/A-2u (ISO 19005-2).');
	for (const name of summary.pdfA?.oversized ?? [])
		lines.push(
			`Not saved as PDF/A: a side of ${name} is longer than 200 inches or shorter than 3 points.`,
		);
	for (const page of summary.pages) {
		const how =
			page.mode === 'vector'
				? 'drawn as vectors with selectable text'
				: `saved as a picture (${page.fallback.join(' ') || 'it cannot be drawn as vectors'})`;
		lines.push(`${page.name}: ${how}.`);
		for (const note of page.degraded) lines.push(`${page.name}: ${note}`);
	}
	if (summary.embeddedFonts.length)
		lines.push(`Fonts embedded: ${summary.embeddedFonts.join(', ')}.`);
	if (summary.refusedFonts.length)
		lines.push(
			`Fonts not embedded (not a format this export can embed, or the font licence forbids embedding): ${summary.refusedFonts.join(', ')}.`,
		);
	return lines;
}

/** Show the report of the last PDF export on the panel (or hide it with `undefined`). */
export function showPdfReport(root: ParentNode, summary: PdfReportSummary | undefined): void {
	const report = root.querySelector<HTMLElement>('[data-pdf-report]');
	if (!report) return;
	report.replaceChildren();
	report.hidden = !summary;
	if (!summary) return;
	const doc = report.ownerDocument;
	report.append(el(doc, 'strong', '', `PDF created: ${summary.pages.length} page(s)`));
	const list = el(doc, 'ul');
	for (const line of pdfReportLines(summary)) list.append(el(doc, 'li', '', line));
	report.append(list);
}
