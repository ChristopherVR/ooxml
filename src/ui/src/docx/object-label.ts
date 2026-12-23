// The placeholder names of embedded objects and controls, as the core reads them from a file
// (`ooxml-core` `docx/object-labels.ts`), in the language of the editor.
import { translate, type EditorLocale, type LocalizationKey } from './localization';

const KINDS: ReadonlySet<string> = new Set([
	'Embedded object',
	'Embedded Excel workbook',
	'Embedded Word document',
	'Embedded PowerPoint presentation',
	'Embedded Visio drawing',
	'Embedded PDF document',
	'Linked picture',
	'ActiveX control',
	'Text box',
	'List box',
	'Combo box',
	'Check box',
	'Option button',
	'Toggle button',
	'Command button',
	'Label',
	'Image control',
	'Spin button',
	'Scroll bar',
] satisfies LocalizationKey[]);

/** `Command button: Send` with its kind translated; the caption is the file's own text. */
export function objectLabel(locale: EditorLocale, label: string): string {
	const end = label.indexOf(': ');
	const kind = end < 0 ? label : label.slice(0, end);
	if (!KINDS.has(kind)) return label;
	return translate(locale, kind as LocalizationKey) + label.slice(kind.length);
}
