import type { EditorView } from 'prosemirror-view';
import { NodeSelection } from 'prosemirror-state';
import type { DocumentModel } from 'ooxml-core/docx';
import type { EditorLocale } from './localization';
import { findLocalizedControl, formatPageStatus, formatWordCount, translate } from './localization';
import { syncParagraphControls, syncFormatControls } from './ribbon-controls';
import { syncFontControls } from './font-sync';
import { syncMultilingualControls } from './multilingual-ribbon';
import { syncStylePicker } from './paragraph-styles';
import { syncCharacterStylePicker } from './character-style-picker';
import { canExecuteTableCommand, tableCommandUnavailableReason } from './table-commands';
import type { RibbonAction } from './ribbon';
import { documentWordCount, forcesTrackChanges, formattingLimited } from 'ooxml-core/docx/ui';
import { syncSpellingButton } from './spelling';
import { syncIndentInputs } from './indent-commands';
import { syncParagraphToggles } from './paragraph-toggle-sync';
import { syncContextualTabs } from './contextual-tabs';
import { syncArrange } from './arrange-ribbon';
import { syncShapeFormat } from './shape-format-ribbon';
import { syncPictureFormat } from './picture-format-ribbon';
import { syncChartDesign } from './chart-design-ribbon';
import { tablePropertiesContext } from './table-properties';
import { syncRuler } from './ruler-sync';
import { changeAtCursor, hasAnyChange } from './review-commands';
import { revisionPolicyAllows, type ResolvedWordRevisionPolicy } from './revision-policy';
import { commentIdsAtSelection, hasCommentAnchors } from './comment-commands';
import { syncProtectionControls } from './protection-controls';

const READ_ONLY_ACTIONS = new Set([
	'Find and replace',
	'Zoom',
	'Show hidden text',
	'Page thumbnails',
	'Navigation pane',
	'Layout view',
	'Show Level',
	'Print',
	'Copy',
	'Help',
	'Select all',
	'Show paragraph marks',
	'Zoom to 100%',
	'Page width',
	'One page',
	'Word count',
	'Spelling',
	'Read aloud',
	'Gridlines',
	'Ruler',
	'Comments',
]);

const ribbonActions = new WeakMap<HTMLButtonElement, { source: string; action: RibbonAction }>();

function ribbonAction(button: HTMLButtonElement): RibbonAction | undefined {
	const source = button.dataset.action;
	if (source === undefined) return undefined;
	const cached = ribbonActions.get(button);
	if (cached?.source === source) return cached.action;
	const action: RibbonAction = JSON.parse(source);
	ribbonActions.set(button, { source, action });
	return action;
}

export function refreshEditorControls(
	toolbar: HTMLElement | undefined,
	view: EditorView | undefined,
	model: DocumentModel,
	readOnly: boolean,
	collaboration: boolean,
	locale: EditorLocale,
	language: string,
	printPageStatus?: { current: number; total: number } | null,
	commentsOpen = false,
	canEditComments = !readOnly && !collaboration,
	canAuthorStyles = !readOnly && !collaboration && !model.protection?.enforced,
	printLayout = false,
	revisions: { policy: ResolvedWordRevisionPolicy; author: string } = {
		policy: { accept: 'any', reject: 'any' },
		author: '',
	},
): { pageText: string; wordText: string } | undefined {
	toolbar
		?.querySelectorAll<HTMLButtonElement | HTMLSelectElement | HTMLInputElement>(
			'.ribbon-group :is(button, input, select):not([data-table-command])',
		)
		.forEach((control) => {
			const label = control.dataset.localearialabel ?? control.getAttribute('aria-label');
			const disabled =
				control.hasAttribute('data-unavailable') ||
				(readOnly && !READ_ONLY_ACTIONS.has(label ?? ''));
			if (control.disabled !== disabled) control.disabled = disabled;
		});
	if (!view) return undefined;
	const { state } = view;
	if (toolbar) {
		syncMultilingualControls(toolbar, state);
		syncStylePicker(toolbar, view, model, locale, canAuthorStyles);
		syncCharacterStylePicker(toolbar, view, model, locale);
		syncFormatControls(toolbar, state);
		for (const button of toolbar.querySelectorAll<HTMLButtonElement>('button[data-action]')) {
			const action = ribbonAction(button);
			if (!action) continue;
			if (action.type === 'comments' && action.key === 'add') {
				button.disabled = readOnly || !canEditComments || !view.editable;
				if (button.disabled)
					button.setAttribute(
						'aria-description',
						translate(locale, 'Not available in this editor'),
					);
				else button.removeAttribute('aria-description');
			}
			if (action.type === 'tableEdit') {
				button.disabled =
					readOnly || Boolean(collaboration) || !canExecuteTableCommand(view, action.key);
				const reason = button.disabled && tableCommandUnavailableReason(action.key);
				if (reason) button.setAttribute('aria-description', translate(locale, reason));
				else button.removeAttribute('aria-description');
			}
			if (
				action.type === 'formatDialog' &&
				(action.kind === 'phoneticGuide' || action.kind === 'textEffects')
			)
				button.disabled = readOnly || formattingLimited(state);
			if (action.type === 'formatDialog' && action.kind === 'tableProperties')
				button.disabled = readOnly || !tablePropertiesContext(state);
			if (action.type === 'formatDialog' && action.kind === 'splitCells')
				button.disabled =
					readOnly || Boolean(collaboration) || !canExecuteTableCommand(view, 'splitCell');
			if (action.type === 'formatDialog' && action.kind === 'deleteCells')
				button.disabled =
					readOnly ||
					Boolean(collaboration) ||
					!(['deleteCellsLeft', 'deleteCellsUp', 'deleteRow', 'deleteColumn'] as const).some(
						(command) => canExecuteTableCommand(view, command),
					);
			if (action.type === 'formatDialog' && action.kind === 'insertCells')
				button.disabled =
					readOnly ||
					Boolean(collaboration) ||
					!(['insertCellsRight', 'insertCellsDown', 'rowBefore', 'columnBefore'] as const).some(
						(command) => canExecuteTableCommand(view, command),
					);
		}
		syncFontControls(toolbar, state);
		syncParagraphControls(toolbar, state);
		syncSpellingButton(toolbar, view);
		syncIndentInputs(toolbar, state);
		syncParagraphToggles(toolbar, view, model);
		syncContextualTabs(toolbar, state);
		syncShapeFormat(toolbar, state, view.editable && !readOnly);
		syncPictureFormat(toolbar, state, view.editable && !readOnly, locale);
		syncArrange(toolbar, state, view.editable && !readOnly, locale, printLayout);
		syncChartDesign(toolbar, state, view.editable && !readOnly, model.theme);
		syncRuler(toolbar, view, model);
		const trackButton = findLocalizedControl<HTMLButtonElement>(toolbar, 'Track changes');
		trackButton?.setAttribute('aria-pressed', String(Boolean(model.trackChanges)));
		const commentsButton = findLocalizedControl<HTMLButtonElement>(toolbar, 'Comments');
		commentsButton?.setAttribute('aria-pressed', String(commentsOpen));
		// `customization.revisions`: Accept and Reject follow the author of the change at the caret.
		const atCursor = changeAtCursor(view);
		const may = (mode: 'accept' | 'reject') =>
			revisionPolicyAllows(revisions.policy[mode], atCursor, view.state.doc, revisions.author);
		const anyChange = hasAnyChange(view);
		const acceptAny = anyChange && revisions.policy.accept !== 'none';
		const rejectAny = anyChange && revisions.policy.reject !== 'none';

		const hasComments = hasCommentAnchors(view);
		for (const [label, enabled] of [
			['Accept', may('accept')],
			['Reject', may('reject')],
			['Accept all', acceptAny],
			['Reject all', rejectAny],
			['Accept options', acceptAny],
			['Reject options', rejectAny],
			['Previous change', anyChange],
			['Next change', anyChange],
			['Delete comment', canEditComments && commentIdsAtSelection(view).length > 0],
			['Previous comment', hasComments],
			['Next comment', hasComments],
			[
				'Format picture',
				state.selection instanceof NodeSelection && state.selection.node.type.name === 'image',
			],
		] as const) {
			const control = findLocalizedControl<HTMLButtonElement>(toolbar, label);
			if (control) control.disabled = readOnly || !enabled;
		}
		if (forcesTrackChanges(model.protection)) trackButton?.setAttribute('aria-pressed', 'true');
		syncProtectionControls(toolbar, model.protection, locale);
	}
	const words = documentWordCount(state.doc, language || undefined);
	const pageText = printPageStatus
		? formatPageStatus(locale, printPageStatus.current, printPageStatus.total)
		: formatPageStatus(locale, 1, 1);
	return { pageText, wordText: formatWordCount(locale, words) };
}
