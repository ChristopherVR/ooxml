import {
	DOCUMENT_PROPERTY_CHOICES,
	docInfoFieldResult,
	docPropertyResult,
	resolveWebVideo,
} from 'ooxml-core/docx';
import { checkbox, dialogButton, labelled, selectOf, textInput } from './dialog-fields';
import type { FormatDialog } from './font-dialog';
import { formDialog, note, type InsertPartsHost } from './insert-parts-form';
import { createVideoSearchPanel } from './online-video-search-panel';
import {
	localizeElement,
	translate,
	type EditorLocale,
	type LocalizationKey,
} from './localization';

/**
 * The fields the Field dialog inserts, with the code each starts from: those this package
 * computes, whose result the insertion updates at once as Word's dialog does.
 */
const COMPUTED_FIELDS = [
	['AUTHOR', 'Author', 'AUTHOR'],
	['COMMENTS', 'Comments', 'COMMENTS'],
	['COMPARE', 'Compare', 'COMPARE 1 = 1'],
	['CREATEDATE', 'CreateDate', 'CREATEDATE \\@ "M/d/yyyy h:mm:ss am/pm"'],
	['DATE', 'Date', 'DATE \\@ "M/d/yyyy"'],
	['DOCPROPERTY', 'DocProperty', ''],
	['EDITTIME', 'EditTime', 'EDITTIME'],
	['FILENAME', 'FileName', 'FILENAME'],
	['=', '= (Formula)', '='],
	['IF', 'If', 'IF 1 = 1 "Yes" "No"'],
	['KEYWORDS', 'Keywords', 'KEYWORDS'],
	['LASTSAVEDBY', 'LastSavedBy', 'LASTSAVEDBY'],
	['NUMCHARS', 'NumChars', 'NUMCHARS'],
	['NUMPAGES', 'NumPages', 'NUMPAGES'],
	['NUMWORDS', 'NumWords', 'NUMWORDS'],
	['PAGE', 'Page', 'PAGE'],
	['PRINTDATE', 'PrintDate', 'PRINTDATE \\@ "M/d/yyyy h:mm:ss am/pm"'],
	['QUOTE', 'Quote', 'QUOTE ""'],
	['REVNUM', 'RevNum', 'REVNUM'],
	['SAVEDATE', 'SaveDate', 'SAVEDATE \\@ "M/d/yyyy h:mm:ss am/pm"'],
	['SECTION', 'Section', 'SECTION'],
	['SECTIONPAGES', 'SectionPages', 'SECTIONPAGES'],
	['SUBJECT', 'Subject', 'SUBJECT'],
	['TIME', 'Time', 'TIME \\@ "h:mm am/pm"'],
	['TITLE', 'Title', 'TITLE'],
] as const;

/** Word fields that need data from outside the document: listed, but not available. */
const UNAVAILABLE_FIELDS = ['DDE', 'IncludePicture', 'IncludeText', 'Link'] as const;

/**
 * Insert > Quick Parts > Field...: a field name gives its code, which the Field codes box shows
 * and lets the user complete (switches, a formula); Preserve formatting during updates adds
 * `\* MERGEFORMAT`, on by default as in Word.
 */
export function createFieldDialog(host: InsertPartsHost): FormatDialog {
	const names = document.createElement('select');
	names.size = 10;
	names.style.minHeight = '13em';
	for (const [value, label] of COMPUTED_FIELDS) names.append(new Option(label, value));
	for (const label of UNAVAILABLE_FIELDS) {
		const option = new Option(label, label);
		option.disabled = true;
		names.append(option);
	}
	const property = selectOf([]);
	const code = textInput();
	code.spellcheck = false;
	const preserve = checkbox('Preserve formatting during updates');
	const ok = dialogButton('OK', true);
	const cancel = dialogButton('Cancel');
	const propertyRow = labelled('Property', property);
	const sync = () => {
		propertyRow.hidden = names.value !== 'DOCPROPERTY';
		const chosen = COMPUTED_FIELDS.find(([value]) => value === names.value);
		code.value =
			names.value === 'DOCPROPERTY' ? `DOCPROPERTY ${quoted(property.value)}` : (chosen?.[2] ?? '');
	};
	names.addEventListener('change', sync);
	property.addEventListener('change', sync);
	return formDialog(host, {
		title: 'Field',
		className: 'dve-field-dialog',
		content: [
			labelled('Field names', names),
			propertyRow,
			labelled('Field codes', code),
			preserve.wrapper,
			note('Fields shown in grey are not computed by this editor.'),
		],
		ok,
		cancel,
		first: names,
		inputs: [names, property, code],
		reset() {
			const custom = host.properties().custom.map((item) => item.name);
			const builtIn = DOCUMENT_PROPERTY_CHOICES.map((choice) => choice.label);
			property.replaceChildren(...[...builtIn, ...custom].map((label) => new Option(label, label)));
			names.selectedIndex = COMPUTED_FIELDS.findIndex(([value]) => value === 'DOCPROPERTY');
			preserve.input.checked = true;
			sync();
			return true;
		},
		valid: () => code.value.trim() !== '' && code.value.trim() !== '=',
		apply() {
			const instruction = code.value.trim();
			const merge = preserve.input.checked && !/\\\*\s*mergeformat/i.test(instruction);
			const instr = ` ${instruction}${merge ? ' \\* MERGEFORMAT' : ''} `;
			const properties = host.properties();
			const result = docPropertyResult(instr, properties) ?? docInfoFieldResult(instr, properties);
			host.insertField(instr, result?.trim() ? result : ' ');
			return true;
		},
	});
}

const quoted = (name: string): string =>
	/^\S+$/.test(name) ? name : `"${name.replace(/"/g, '')}"`;

/** Insert > Online Video: an embed code or address, checked against the host's allow-list. */
export function createOnlineVideoDialog(host: InsertPartsHost): FormatDialog {
	const embed = document.createElement('textarea');
	embed.rows = 3;
	embed.spellcheck = false;
	const allowed = note('');
	const message = note('');
	message.setAttribute('role', 'alert');
	const ok = dialogButton('Insert', true);
	const cancel = dialogButton('Cancel');
	let locale: EditorLocale = 'en';
	const check = () => resolveWebVideo(embed.value, host.onlineVideoHosts());
	const search = createVideoSearchPanel(host.onlineVideoHosts, (result) => {
		embed.value = result.url;
		embed.dispatchEvent(new Event('input'));
		embed.focus();
	});
	const dialog = formDialog(host, {
		title: 'Insert Video',
		className: 'dve-online-video-dialog',
		content: [search.element, labelled('Video embed code or address', embed), allowed, message],
		ok,
		cancel,
		first: embed,
		inputs: [embed],
		reset() {
			embed.value = '';
			allowed.textContent = `${translate(locale, 'Allowed sites' as LocalizationKey)}: ${host.onlineVideoHosts().join(', ')}`;
			message.textContent = '';
			search.reset(host.onlineVideoSearch(), locale);
			return host.onlineVideoHosts().length > 0;
		},
		valid() {
			const result = embed.value.trim() ? check() : undefined;
			message.textContent =
				!result || result.ok
					? ''
					: result.reason === 'host'
						? 'This video site is not allowed by the host of this editor.'
						: 'Paste an embed code or an https address of the video player.';
			localizeElement(message, locale);
			return Boolean(result?.ok);
		},
		apply() {
			const result = check();
			if (!result.ok) return false;
			search.cancel();
			host.insertWebVideo(result.spec);
			return true;
		},
	});
	return {
		...dialog,
		setLocale(next) {
			locale = next;
			dialog.setLocale(next);
		},
		get isOpen() {
			return dialog.isOpen;
		},
	};
}
