import type { EditorView } from 'prosemirror-view';
import {
	checkbox,
	dialogButton,
	fieldset,
	labelled,
	listInput,
	row,
	selectOf,
	setTriState,
	textInput,
} from './dialog-fields';
import {
	applyFontFormat,
	readFontFormat,
	type FontFormat,
	type FontFormatChanges,
	type UnderlineKind,
} from './font-format';
import { dialogColorField } from './dialog-color-field';
import { closeRibbonPopover } from './ribbon-popover';
import { focusView } from './focus-view';
import { type EditorLocale } from './localization';
import { FONT_FAMILIES, fontFamilyItems, parseFontFamily, parseFontSize } from './ribbon-combo';
import { createFontAdvanced } from './font-advanced';
import { createFontDialogTabs } from './font-dialog-tabs';
import { closeHistory } from 'prosemirror-history';
import {
	createDialogShell,
	dialogActions,
	isDialogOpen,
	setDialogOpen,
	onDialogDismiss,
	localizeDialog,
} from './dialog-shell';

export interface FormatDialog {
	element: HTMLElement;
	open(opener?: HTMLElement): void;
	close(): void;
	setLocale(locale: EditorLocale): void;
	readonly isOpen: boolean;
}

type Style = 'regular' | 'italic' | 'bold' | 'boldItalic';
const UNDERLINES: ReadonlyArray<readonly [UnderlineKind, string]> = [
	['none', '(none)'],
	['single', 'Single'],
	['double', 'Double'],
	['dotted', 'Dotted'],
	['dash', 'Dashed'],
	['wave', 'Wave'],
];

const styleOf = (bold: boolean, italic: boolean): Style =>
	bold ? (italic ? 'boldItalic' : 'bold') : italic ? 'italic' : 'regular';

/** Word's Font dialog: family, style, size, colour, underline, effects and character spacing. */
export function createFontDialog(
	getView: () => EditorView | undefined,
	getHistoryView = getView,
	getFamilies: () => readonly string[] | undefined = () => undefined,
): FormatDialog {
	const element = createDialogShell('Font', 'dve-format-dialog dve-font-dialog');
	const dirty = new Set<keyof FontFormat>();
	const mark = (...fields: Array<keyof FontFormat>) => {
		for (const field of fields) dirty.add(field);
		refreshPreview();
	};
	const advanced = createFontAdvanced(mark);
	const tabs = createFontDialogTabs();

	const { input: family, list } = listInput(FONT_FAMILIES);
	const style = selectOf([
		['regular', 'Regular'],
		['italic', 'Italic'],
		['bold', 'Bold'],
		['boldItalic', 'Bold Italic'],
	]);
	const size = textInput({ inputMode: 'decimal' });
	const colorField = dialogColorField('Font color');
	const color = colorField.input;
	const underline = selectOf(UNDERLINES);
	const underlineField = dialogColorField('Underline color');
	const underlineColor = underlineField.input;
	const automatic = checkbox('Automatic');
	const effects = {
		strike: checkbox('Strikethrough'),
		doubleStrike: checkbox('Double strikethrough'),
		superscript: checkbox('Superscript'),
		subscript: checkbox('Subscript'),
		smallCaps: checkbox('Small caps'),
		caps: checkbox('All caps'),
		hidden: checkbox('Hidden'),
	};
	const previewBox = document.createElement('div');
	previewBox.className = 'dve-format-preview';
	const preview = document.createElement('span');
	preview.textContent = 'AaBbYyZz office affinity';
	preview.setAttribute('aria-hidden', 'true');
	previewBox.append(preview);

	const effectBoxes = Object.values(effects).map((item) => item.wrapper);
	tabs.basic.append(
		row(labelled('Font', family), labelled('Font style', style), labelled('Size', size)),
		row(colorField.element, labelled('Underline style', underline), underlineField.element),
		automatic.wrapper,
		fieldset('Effects', ...effectBoxes),
	);
	tabs.advanced.append(advanced.element);
	element.append(tabs.list, tabs.basic, tabs.advanced, previewBox);
	element.append(list);
	const cancel = dialogButton('Cancel');
	const confirm = dialogButton('OK', true);
	const actions = dialogActions(cancel, confirm);
	element.append(actions);

	let initial: ReturnType<typeof readFontFormat> | undefined;

	const refreshPreview = () => {
		const bold = style.value === 'bold' || style.value === 'boldItalic';
		const italic = style.value === 'italic' || style.value === 'boldItalic';
		const points = parseFontSize(size.value) ?? 11;
		const lines = [
			underline.value !== 'none' ? 'underline' : '',
			effects.strike.input.checked || effects.doubleStrike.input.checked ? 'line-through' : '',
		].filter(Boolean);
		Object.assign(preview.style, {
			fontFamily: parseFontFamily(family.value) ? `"${family.value}", sans-serif` : '',
			fontSize: `${Math.min(30, Math.max(10, points * 1.3))}px`,
			fontWeight: bold ? '700' : '400',
			fontStyle: italic ? 'italic' : 'normal',
			color: color.value,
			textDecorationLine: lines.join(' '),
			textDecorationStyle:
				underline.value === 'double' || effects.doubleStrike.input.checked
					? 'double'
					: underline.value === 'dotted'
						? 'dotted'
						: underline.value === 'dash'
							? 'dashed'
							: underline.value === 'wave'
								? 'wavy'
								: 'solid',
			textDecorationColor: automatic.input.checked ? '' : underlineColor.value,
			textTransform: effects.caps.input.checked ? 'uppercase' : 'none',
			fontVariant: effects.smallCaps.input.checked ? 'small-caps' : 'normal',
			verticalAlign: effects.superscript.input.checked
				? 'super'
				: effects.subscript.input.checked
					? 'sub'
					: 'baseline',
			opacity: effects.hidden.input.checked ? '0.5' : '1',
			...advanced.previewStyle(points),
		});
	};

	family.addEventListener('input', () => mark('family'));
	size.addEventListener('input', () => mark('size'));
	style.addEventListener('change', () => mark('bold', 'italic'));
	color.addEventListener('input', () => mark('color'));
	underline.addEventListener('change', () => mark('underline'));
	underlineColor.addEventListener('input', () => {
		automatic.input.checked = false;
		mark('underlineColor');
	});
	automatic.input.addEventListener('change', () => mark('underlineColor'));
	for (const [field, item] of Object.entries(effects))
		item.input.addEventListener('change', () => {
			item.input.indeterminate = false;
			if (item.input.checked && field === 'superscript') effects.subscript.input.checked = false;
			if (item.input.checked && field === 'subscript') effects.superscript.input.checked = false;
			mark(
				field === 'superscript' || field === 'subscript' ? 'script' : (field as keyof FontFormat),
			);
		});

	const collect = (): FontFormatChanges => {
		const changes: Record<string, unknown> = {};
		if (dirty.has('family')) {
			const name = parseFontFamily(family.value);
			if (name) changes.family = name;
		}
		if (dirty.has('size')) {
			const points = parseFontSize(size.value);
			if (points !== null) changes.size = points;
		}
		if (dirty.has('color')) {
			changes.color = color.value;
			if (colorField.theme) changes.colorTheme = colorField.theme;
		}
		if (dirty.has('bold') || dirty.has('italic')) {
			changes.bold = style.value === 'bold' || style.value === 'boldItalic';
			changes.italic = style.value === 'italic' || style.value === 'boldItalic';
		}
		if (dirty.has('underline')) changes.underline = underline.value as UnderlineKind;
		if (dirty.has('underlineColor')) {
			changes.underlineColor = automatic.input.checked ? null : underlineColor.value;
			if (!automatic.input.checked && underlineField.theme)
				changes.underlineColorTheme = underlineField.theme;
		}
		for (const key of ['strike', 'doubleStrike', 'smallCaps', 'caps', 'hidden'] as const)
			if (dirty.has(key)) changes[key] = effects[key === 'hidden' ? 'hidden' : key].input.checked;
		if (dirty.has('script'))
			changes.script = effects.superscript.input.checked
				? 'superscript'
				: effects.subscript.input.checked
					? 'subscript'
					: 'none';
		Object.assign(changes, advanced.collect(dirty));
		return changes as FontFormatChanges;
	};

	const close = () => {
		closeRibbonPopover(element);
		setDialogOpen(element, false);
		element.replaceChildren();
		focusView(getView());
	};
	const submit = () => {
		const view = getView();
		if (!advanced.valid(dirty, tabs.showAdvanced)) return;
		if (view?.editable) {
			const historyView = getHistoryView() ?? view;
			historyView.dispatch(closeHistory(historyView.state.tr));
			applyFontFormat(view, collect());
			historyView.dispatch(closeHistory(historyView.state.tr));
		}
		close();
	};
	cancel.addEventListener('click', close);
	confirm.addEventListener('click', submit);
	onDialogDismiss(element, close);
	element.addEventListener('keydown', (event) => {
		if (event.key === 'Enter' && event.target instanceof HTMLInputElement) {
			event.preventDefault();
			submit();
		}
	});

	// The fields exist in the document only while the dialog is open, so their names never
	// collide with the ribbon's controls of the same name (Line spacing, Font size, ...).
	const content = [...element.childNodes];
	element.replaceChildren();
	let locale: EditorLocale = 'en';
	return {
		element,
		open() {
			const view = getView();
			if (!view?.editable) return;
			list.replaceChildren(...fontFamilyItems(getFamilies()).map((name) => new Option(name)));
			element.replaceChildren(...content);
			localizeDialog(element, locale);
			initial = readFontFormat(view.state);
			dirty.clear();
			tabs.reset();
			advanced.reset(initial);
			family.value = initial.family ?? '';
			size.value = initial.size === null ? '' : String(initial.size);
			if (initial.bold === null || initial.italic === null) style.selectedIndex = -1;
			else style.value = styleOf(initial.bold, initial.italic);
			colorField.set(initial.color ?? '#000000');
			if (initial.underline === null) underline.selectedIndex = -1;
			else underline.value = initial.underline;
			automatic.input.checked = initial.underlineColor === null;
			underlineField.set(initial.underlineColor ?? '#000000');
			setTriState(effects.strike.input, initial.strike);
			setTriState(effects.doubleStrike.input, initial.doubleStrike);
			setTriState(
				effects.superscript.input,
				initial.script === null ? null : initial.script === 'superscript',
			);
			setTriState(
				effects.subscript.input,
				initial.script === null ? null : initial.script === 'subscript',
			);
			setTriState(effects.smallCaps.input, initial.smallCaps);
			setTriState(effects.caps.input, initial.caps);
			setTriState(effects.hidden.input, initial.hidden);
			refreshPreview();
			setDialogOpen(element, true);
			family.focus();
			family.select();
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
