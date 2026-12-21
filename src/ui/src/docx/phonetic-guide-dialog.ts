// Home > Phonetic Guide, loaded when it is first opened. Each row is a stretch of the selection with
// the reading to give it; a blank reading leaves plain text, or takes an existing guide off.
import type { EditorView } from 'prosemirror-view';
import { closeHistory } from 'prosemirror-history';
import { isStRubyAlign, type RubyOptions, type StRubyAlign } from 'ooxml-core/docx';
import { refusesFormatting } from 'ooxml-core/docx/ui';
import {
	dialogButton,
	labelled,
	listInput,
	numberInput,
	row,
	selectOf,
	textInput,
} from './dialog-fields';
import {
	createDialogShell,
	dialogActions,
	isDialogOpen,
	localizeDialog,
	onDialogDismiss,
	setDialogOpen,
} from './dialog-shell';
import { focusView } from './focus-view';
import type { FormatDialog } from './font-dialog';
import { addLazyStrings } from './lazy-strings';
import {
	translate,
	translateTemplate,
	type EditorLocale,
	type LocalizationKey,
} from './localization';
import { phoneticGuideStrings } from './locales/phonetic-guide';
import { applyGuides, readGuides, type GuideSession } from './phonetic-guide';
import { fontFamilyItems } from './ribbon-combo';

addLazyStrings(phoneticGuideStrings);

const ALIGNMENTS: ReadonlyArray<readonly [StRubyAlign, string]> = [
	['center', 'Center'],
	['left', 'Left'],
	['right', 'Right'],
	['distributeLetter', 'Distributed (0-1-0)'],
	['distributeSpace', 'Distributed (1-2-1)'],
	['rightVertical', 'Right Vertical'],
];
type Field = 'alignment' | 'offset' | 'size' | 'font';

const message = (locale: EditorLocale, text: string) => translate(locale, text as LocalizationKey);
const ERRORS = {
	tracked: 'Phonetic guides are not tracked yet. Turn off Track Changes to add or change one.',
	select: 'Select text within one paragraph, or an existing guide.',
	paragraphs: 'Select text within one paragraph, or an existing guide.',
	tooMany: 'Select no more than 50 characters or words.',
	empty: 'Select text within one paragraph, or an existing guide.',
	reading: 'A reading is one line of up to 100 characters.',
	moved: 'This text has changed. Close this dialog, select the text again and repeat.',
	numbers: 'Offset 0 to 1638 points, size 1 to 1638 points.',
} as const;

export function createPhoneticGuideDialog(
	getView: () => EditorView | undefined,
	getHistoryView = getView,
	getFamilies: () => readonly string[] | undefined = () => undefined,
	recordsChanges: () => boolean = () => false,
): FormatDialog {
	const element = createDialogShell('Phonetic Guide', 'dve-format-dialog dve-phonetic-dialog');
	const note = document.createElement('p');
	note.textContent = 'Type each reading yourself: the editor does not suggest readings.';
	const status = document.createElement('p');
	status.setAttribute('role', 'status');
	status.className = 'dve-dialog-error';
	const rows = document.createElement('div');
	rows.setAttribute('role', 'group');
	const alignment = selectOf(ALIGNMENTS.map(([value, label]) => [value, label] as const));
	const offset = numberInput(0, 1638, 0.5);
	const size = numberInput(1, 1638, 0.5);
	const { input: font, list } = listInput([]);
	const preview = document.createElement('div');
	preview.className = 'dve-format-preview';
	preview.setAttribute('aria-hidden', 'true');
	const clear = dialogButton('Clear Reading');
	const remove = dialogButton('Remove Guide');
	const cancel = dialogButton('Cancel');
	const confirm = dialogButton('OK', true);
	element.append(
		note,
		status,
		rows,
		row(labelled('Alignment', alignment), labelled('Offset (points)', offset)),
		row(labelled('Font', font), labelled('Size (points)', size)),
		preview,
		list,
		dialogActions(clear, remove, cancel, confirm),
	);
	const content = [...element.childNodes];
	element.replaceChildren();

	let locale: EditorLocale = 'en';
	let session: GuideSession | undefined;
	let inputs: HTMLInputElement[] = [];
	const dirty = new Set<Field>();
	const mark = (field: Field) => {
		dirty.add(field);
		refresh();
	};

	function refresh(): void {
		preview.replaceChildren();
		inputs.forEach((input, index) => {
			const unit = session?.rows[index];
			if (!unit) return;
			const guide = document.createElement('ruby');
			guide.append(unit.base);
			if (!input.value.trim()) return void preview.append(unit.base);
			const reading = document.createElement('rt');
			reading.textContent = input.value;
			if (Number(size.value) > 0) reading.style.fontSize = `${Number(size.value)}pt`;
			if (font.value) reading.style.fontFamily = font.value;
			guide.append(reading);
			guide.style.rubyAlign =
				alignment.value === 'left' || alignment.value === 'right' ? 'start' : 'center';
			if (alignment.value === 'rightVertical')
				guide.style.setProperty('ruby-position', 'inter-character');
			preview.append(guide, ' ');
		});
		remove.disabled = !session?.rows.some((unit) => unit.kind === 'ruby');
	}

	const close = () => {
		setDialogOpen(element, false);
		element.replaceChildren();
		session = undefined;
		focusView(getView());
	};
	const show = (key: keyof typeof ERRORS) => {
		status.textContent = message(locale, ERRORS[key]);
	};
	const changes = (): RubyOptions => {
		const result: RubyOptions = {};
		if (dirty.has('alignment') && isStRubyAlign(alignment.value))
			result.alignment = alignment.value;
		if (dirty.has('offset') && offset.value !== '') result.raisePt = Number(offset.value);
		if (dirty.has('size') && size.value !== '') result.sizePt = Number(size.value);
		if (dirty.has('font')) result.fontFamily = font.value.trim();
		return result;
	};
	const submit = (readings = inputs.map((input) => input.value)) => {
		const view = getView();
		if (!view?.editable || !session) return close();
		if (recordsChanges()) return show('tracked');
		const history = getHistoryView() ?? view;
		history.dispatch(closeHistory(history.state.tr));
		const problem = applyGuides(view, session, readings, changes());
		history.dispatch(closeHistory(history.state.tr));
		if (problem) return show(problem);
		close();
	};
	cancel.addEventListener('click', close);
	confirm.addEventListener('click', () => submit());
	remove.addEventListener('click', () => submit(inputs.map(() => '')));
	clear.addEventListener('click', () => {
		const target = inputs.find(
			(input) => input === document.activeElement || input.matches(':focus-within'),
		);
		const input = target ?? inputs[0];
		if (input) {
			input.value = '';
			input.focus();
		}
		refresh();
	});
	alignment.addEventListener('change', () => mark('alignment'));
	offset.addEventListener('input', () => mark('offset'));
	size.addEventListener('input', () => mark('size'));
	font.addEventListener('input', () => mark('font'));
	onDialogDismiss(element, close);
	// Enter and Escape of an IME composition take or drop its text; neither is for the dialog. In the
	// capture phase: the frame closes on Escape before the listener below.
	element.addEventListener(
		'keydown',
		(event) => {
			if (event.isComposing || event.keyCode === 229) event.stopPropagation();
		},
		true,
	);
	element.addEventListener('keydown', (event) => {
		if (event.key === 'Enter' && event.target instanceof HTMLInputElement) {
			event.preventDefault();
			submit();
		}
	});

	return {
		element,
		open() {
			const view = getView();
			if (!view?.editable || refusesFormatting(view)) return;
			element.replaceChildren(...content);
			localizeDialog(element, locale);
			const read = recordsChanges() ? { error: 'tracked' as const } : readGuides(view.state);
			dirty.clear();
			rows.replaceChildren();
			inputs = [];
			session = 'session' in read ? read.session : undefined;
			status.textContent = 'error' in read ? message(locale, ERRORS[read.error]) : '';
			confirm.disabled = clear.disabled = !session;
			if (session) {
				const { properties, defaults } = session;
				alignment.value = properties?.alignment ?? 'center';
				if (properties && properties.alignment === null) alignment.selectedIndex = -1;
				offset.value = String(properties ? (properties.offset ?? '') : defaults.offset);
				size.value = String(properties ? (properties.size ?? '') : defaults.size);
				font.value = properties?.font ?? '';
				list.replaceChildren(...fontFamilyItems(getFamilies()).map((name) => new Option(name)));
				for (const unit of session.rows) {
					const input = textInput();
					input.value = unit.reading;
					input.maxLength = 100;
					input.lang = '';
					input.setAttribute(
						'aria-label',
						translateTemplate(locale, 'Reading for {text}' as LocalizationKey, { text: unit.base }),
					);
					input.addEventListener('input', refresh);
					const base = document.createElement('span');
					base.textContent = unit.base;
					base.className = 'dve-phonetic-base';
					inputs.push(input);
					rows.append(row(base, input));
				}
			}
			refresh();
			setDialogOpen(element, true);
			(inputs[0] ?? cancel).focus();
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
