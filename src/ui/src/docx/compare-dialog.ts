import {
	compareDocuments,
	revisionSpans,
	type CompareDocumentsOptions,
	type CompareDocumentsResult,
	type UncomparedDocumentPart,
} from 'ooxml-core/docx';
import { currentModel } from './current-model';
import {
	checkbox,
	dialogButton,
	fieldset,
	labelled,
	row,
	selectOf,
	textInput,
} from './dialog-fields';
import {
	createDialogShell,
	dialogActions,
	localizeDialog,
	onDialogDismiss,
	setDialogOpen,
} from './dialog-shell';
import type { EditorCore } from './editor-core';
import { saveEditorModel } from './editor-save';
import { openGeneratedDocument } from './file-commands';
import {
	translate,
	translateTemplate,
	type EditorLocale,
	type LocalizationKey,
} from './localization';
import css from './styles/compare-dialog.css?raw';

const settings = {
	compareMoves: 'Moves',
	compareComments: 'Comments',
	compareFormatting: 'Formatting',
	compareHeaders: 'Headers and footers',
	compareFootnotes: 'Footnotes and endnotes',
	compareTextBoxes: 'Text boxes',
} as const satisfies Partial<Record<keyof CompareDocumentsOptions, LocalizationKey>>;

const parts: Record<UncomparedDocumentPart, LocalizationKey> = {
	headersAndFooters: settings.compareHeaders,
	notes: settings.compareFootnotes,
	comments: settings.compareComments,
	textBoxes: settings.compareTextBoxes,
	moves: settings.compareMoves,
	paragraphFormatting: 'Paragraph formatting',
	tableFormatting: 'Table formatting',
	sections: 'Sections',
};

function preview(result: CompareDocumentsResult, locale: EditorLocale): HTMLElement {
	const text = document.createElement('div');
	text.className = 'dve-compare-preview';
	text.tabIndex = 0;
	text.setAttribute('role', 'region');
	text.setAttribute('aria-label', translate(locale, 'Body text preview'));
	for (const { kind, text: content } of revisionSpans(result.model)) {
		const span = document.createElement(
			kind === 'insert'
				? 'ins'
				: kind === 'delete'
					? 'del'
					: kind === 'formatChange'
						? 'mark'
						: 'span',
		);
		span.textContent = content.replaceAll('¶', '¶\n');
		text.append(span);
	}
	const output = document.createElement('div');
	output.append(text);
	if (result.notCompared.length) {
		const detail = document.createElement('p');
		const labels = result.notCompared.map((part) => translate(locale, parts[part]));
		detail.textContent = `${translate(locale, 'Skipped or partly compared')}: ${labels.join(', ')}`;
		output.append(detail);
	}
	for (const message of result.warnings) {
		const warning = document.createElement('p');
		warning.textContent = message;
		output.append(warning);
	}
	return output;
}

/** Compare operates on copies. The host may open the resulting DOCX in a separate editing
 * session. By default the browser downloads it, keeping even unsaved edits in the source. */
export function openCompareDialog(core: EditorCore): void {
	const frame = core.element.shadowRoot?.querySelector('.dve-frame');
	const permitted = () =>
		!core.viewOptions.customization.hiddenActions.includes('compare-documents');
	if (!frame || !permitted() || core.loading || frame.querySelector('.dve-compare-dialog')) return;
	const { locale, loadGeneration } = core;
	const dialog = createDialogShell('Compare Documents', 'dve-format-dialog dve-compare-dialog');
	const style = document.createElement('style');
	style.textContent = css;
	const mode = selectOf([
		['original', 'Original document'],
		['revised', 'Revised document'],
		['both', 'Choose two files'],
	]);
	if (core.loaded?.encryptedSource) {
		mode.value = 'both';
		mode.disabled = true;
	}
	function file() {
		const input = document.createElement('input');
		input.type = 'file';
		input.accept = '.docx';
		return input;
	}
	const original = file(),
		revised = file();
	const originalLabel = labelled('Original document', original),
		revisedLabel = labelled('Revised document', revised);
	const author = textInput();
	author.value = core.reviewAuthor;
	author.maxLength = 255;
	const granularity = selectOf([
		['word', 'Word level'],
		['character', 'Character level'],
	]);
	const checks = Object.entries(settings).map(([key, label]) => {
		const { wrapper, input } = checkbox(label);
		input.checked = true;
		return { key, wrapper, input };
	});
	const notice = document.createElement('p');
	notice.textContent =
		'Existing revisions are accepted in the comparison copy. Both source documents stay unchanged.';
	const form = document.createElement('fieldset');
	form.className = 'dve-compare-options';
	form.append(
		labelled('Use current document as', mode),
		originalLabel,
		revisedLabel,
		row(labelled('Label changes with', author), labelled('Show changes at', granularity)),
		fieldset('Comparison settings', ...checks.map(({ wrapper }) => wrapper)),
		notice,
	);
	const status = document.createElement('p');
	status.setAttribute('role', 'status');
	const output = document.createElement('div');
	const compare = dialogButton('Compare', true);
	const download = dialogButton('Download comparison', true);
	const cancel = dialogButton('Close');
	const back = dialogButton('Back');
	dialog.append(style, form, status, output, dialogActions(back, compare, download, cancel));
	localizeDialog(dialog, locale);
	const modeChanged = () => {
		originalLabel.hidden = mode.value === 'original';
		revisedLabel.hidden = mode.value === 'revised';
	};
	mode.addEventListener('change', modeChanged);
	modeChanged();
	let result: CompareDocumentsResult | undefined;
	function showResult(next?: CompareDocumentsResult) {
		result = next;
		form.hidden = compare.hidden = Boolean(next);
		download.hidden = back.hidden = !next;
		output.replaceChildren();
		status.textContent = '';
		if (!next) return;
		const { insertions: i, deletions: d, formatChanges: f } = next.summary;
		status.textContent = translateTemplate(
			locale,
			'Insertions: {i}   Deletions: {d}   Formatting changes: {f}',
			{ i, d, f },
		);
		output.append(preview(next, locale));
		download.focus();
	}
	const close = () => {
		setDialogOpen(dialog, false);
		dialog.remove();
	};
	const current = () => dialog.isConnected && core.loadGeneration === loadGeneration && permitted();
	onDialogDismiss(dialog, close);
	cancel.addEventListener('click', close);
	back.addEventListener('click', () => {
		showResult();
		compare.focus();
	});
	download.addEventListener('click', () => {
		if (!current() || !result) return close();
		openGeneratedDocument(core.element, result.bytes, 'Comparison.docx', 'openComparedDocument');
		close();
	});
	compare.addEventListener('click', async () => {
		if (!current()) return close();
		const first = mode.value === 'original' ? null : original.files?.[0];
		const second = mode.value === 'revised' ? null : revised.files?.[0];
		if (![first, second].every((file) => file === null || (file && /\.docx$/iu.test(file.name)))) {
			status.textContent = translate(locale, 'Choose an unencrypted DOCX file for each document.');
			return;
		}
		form.disabled = compare.disabled = true;
		status.textContent = translate(locale, 'Comparing documents…');
		try {
			if (first === null || second === null) await core.pendingWordDesign;
			if (!current()) return close();
			const bytes = (file: File | null | undefined) =>
				file ? file.arrayBuffer() : saveEditorModel(core, currentModel(core), 'merged');
			const [before, after] = await Promise.all([bytes(first), bytes(second)]);
			if (!current()) return close();
			const compared = await compareDocuments(before, after, {
				author: author.value.trim() || core.reviewAuthor,
				granularity: granularity.value === 'character' ? 'character' : 'word',
				...Object.fromEntries(checks.map(({ key, input }) => [key, input.checked])),
			});
			if (!current()) return close();
			showResult(compared);
		} catch {
			if (!current()) return close();
			status.textContent = translate(
				locale,
				'Unable to compare these documents. Check that both files are valid DOCX documents.',
			);
		} finally {
			form.disabled = compare.disabled = false;
		}
	});
	showResult();
	frame.append(dialog);
	setDialogOpen(dialog, true);
}
