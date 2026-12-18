// Home > Text Effects and Typography, loaded when it is first opened. It writes the run model's own
// `w14` properties through the same command as the Font dialog; a selection whose pieces differ
// shows that field blank, and only the fields the user touches are changed.
import type { EditorView } from 'prosemirror-view';
import { closeHistory } from 'prosemirror-history';
import { MAX_STYLISTIC_SET } from 'ooxml-core/docx';
import { refusesFormatting } from 'ooxml-core/docx/ui';
import { dialogButton, labelled, row, selectOf } from './dialog-fields';
import {
	createDialogShell,
	dialogActions,
	isDialogOpen,
	localizeDialog,
	onDialogDismiss,
	setDialogOpen,
} from './dialog-shell';
import { focusView } from './focus-view';
import { LIGATURE_OPTIONS } from './font-format';
import type { FormatDialog } from './font-dialog';
import { addLazyStrings } from './lazy-strings';
import type { EditorLocale } from './localization';
import { LEVELS, LEVEL_UNIT, TEXT_EFFECT_PRESETS, type LevelField } from './text-effect-presets';
import { textEffectsStrings } from './locales/text-effects';
import css from './styles/text-effects-dialog.css?raw';
import { applyEffects, readEffects, type EffectsChanges } from './text-effects-format';

addLazyStrings(textEffectsStrings);

const FIELD_LABEL: Record<LevelField, string> = {
	outline: 'Outline',
	shadow: 'Shadow',
	glow: 'Glow',
	reflection: 'Reflection',
};
const EFFECT_SELECTS = (Object.keys(LEVELS) as LevelField[]).map(
	(field) =>
		[
			field,
			FIELD_LABEL[field],
			[
				['none', 'None'],
				...LEVELS[field].map((level) => [String(level), `${level}${LEVEL_UNIT[field]}`] as const),
			],
		] as const,
);
const TYPOGRAPHY_SELECTS = [
	['ligatures', 'Ligatures', LIGATURE_OPTIONS],
	[
		'numSpacing',
		'Number spacing',
		[
			['default', 'Default'],
			['proportional', 'Proportional'],
			['tabular', 'Tabular'],
		],
	],
	[
		'numForm',
		'Number form',
		[
			['default', 'Default'],
			['lining', 'Lining'],
			['oldStyle', 'Old-style'],
		],
	],
	[
		'alternates',
		'Contextual alternates',
		[
			['default', 'Default'],
			['on', 'On'],
			['off', 'Off'],
		],
	],
] as const;

export function createTextEffectsDialog(
	getView: () => EditorView | undefined,
	getHistoryView = getView,
): FormatDialog {
	const element = createDialogShell(
		'Text effects and typography',
		'dve-format-dialog dve-effects-dialog',
	);
	const style = document.createElement('style');
	style.textContent = css;
	const gallery = document.createElement('div');
	gallery.setAttribute('role', 'group');
	gallery.setAttribute('aria-label', 'Effects');
	gallery.className = 'dve-effects-gallery';
	const presets = TEXT_EFFECT_PRESETS.map((preset) => {
		const button = dialogButton(preset.label);
		button.setAttribute('aria-pressed', 'false');
		button.dataset.preset = preset.id;
		gallery.append(button);
		return button;
	});
	const controls = new Map<string, HTMLSelectElement>();
	const selects = [...EFFECT_SELECTS, ...TYPOGRAPHY_SELECTS].map(([field, label, options]) => {
		const select = selectOf(options as ReadonlyArray<readonly [string, string]>);
		controls.set(field, select);
		return labelled(label, select);
	});
	const stylistic = selectOf([
		['0', 'Default'],
		...Array.from(
			{ length: MAX_STYLISTIC_SET },
			(_, at) => [String(at + 1), String(at + 1)] as const,
		),
	]);
	controls.set('stylistic', stylistic);
	const note = document.createElement('p');
	note.className = 'dve-dialog-note';
	note.textContent =
		'Not drawn: reflection; in Print Layout, stylistic sets and contextual alternates; in PDF export, any of these effects.';
	const cancel = dialogButton('Cancel');
	const confirm = dialogButton('OK', true);
	element.append(
		style,
		gallery,
		row(...selects.slice(0, 4)),
		row(...selects.slice(4, 6)),
		row(selects[6]!, selects[7]!),
		row(labelled('Stylistic set', stylistic)),
		note,
		dialogActions(cancel, confirm),
	);
	const content = [...element.childNodes];
	element.replaceChildren();

	let locale: EditorLocale = 'en';
	let preset: string | undefined;
	const dirty = new Set<string>();

	const close = () => {
		setDialogOpen(element, false);
		element.replaceChildren();
		focusView(getView());
	};
	/** The field's value, blank where the pieces differ or the value has no name here (a gradient). */
	const show = (field: string, value: string) => {
		const select = controls.get(field);
		if (select) select.value = value;
		if (select && select.value !== value) select.selectedIndex = -1;
	};
	const submit = () => {
		const view = getView();
		if (!view?.editable || refusesFormatting(view)) return close();
		const changes: Record<string, string> = {};
		for (const field of dirty) {
			const value = controls.get(field)?.value;
			if (value !== undefined && value !== '') changes[field] = value;
		}
		if (preset) changes.preset = preset;
		if (Object.keys(changes).length) {
			const history = getHistoryView() ?? view;
			history.dispatch(closeHistory(history.state.tr));
			applyEffects(view, changes as EffectsChanges);
			history.dispatch(closeHistory(history.state.tr));
		}
		close();
	};
	for (const [field, select] of controls) select.addEventListener('change', () => dirty.add(field));
	for (const button of presets)
		button.addEventListener('click', () => {
			preset = button.dataset.preset;
			// A preset sets every effect; the effect fields would only add noise on top of it.
			for (const field of ['outline', 'shadow', 'reflection', 'glow']) dirty.delete(field);
			for (const other of presets) other.setAttribute('aria-pressed', String(other === button));
		});
	cancel.addEventListener('click', close);
	confirm.addEventListener('click', submit);
	onDialogDismiss(element, close);

	return {
		element,
		open() {
			const view = getView();
			if (!view?.editable || refusesFormatting(view)) return;
			element.replaceChildren(...content);
			localizeDialog(element, locale);
			dirty.clear();
			preset = undefined;
			const state = readEffects(view.state);
			for (const [field, value] of Object.entries(state)) show(field, String(value));
			for (const button of presets) button.setAttribute('aria-pressed', 'false');
			setDialogOpen(element, true);
			(presets[0] ?? cancel).focus();
		},
		close,
		setLocale(next: EditorLocale) {
			locale = next;
		},
		get isOpen() {
			return isDialogOpen(element);
		},
	};
}
