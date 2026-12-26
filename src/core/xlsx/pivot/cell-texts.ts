import type { XmlElement } from '../../xml/index';
import { type CellValue, isCellError, type PivotCellTexts, type PivotTable } from '../model';
import { decodeEscapes } from '../read/xml-util';
import { encodeEscapes } from '../write/xml-out';
import { pivotFlag } from './display';

/** What a report shows for errors and for combinations without records (PivotTable Options). */
export function readPivotCellTexts(root: XmlElement): PivotCellTexts | undefined {
	const missing = root.getAttribute('missingCaption');
	const error = root.getAttribute('errorCaption');
	const texts: PivotCellTexts = {
		...(missing ? { missing: decodeEscapes(missing) } : {}),
		...(pivotFlag(root, 'showMissing') === false ? { showMissing: false as const } : {}),
		// The text of errors is kept in the file while it is switched off.
		...(pivotFlag(root, 'showError') ? { error: error ? decodeEscapes(error) : null } : {}),
	};
	return Object.keys(texts).length ? texts : undefined;
}

/** Writes what a definition made here lacks; a loaded one still has its own attributes. */
export function writePivotCellTexts(root: XmlElement, texts: PivotCellTexts | undefined): void {
	if (!texts) return;
	const put = (name: string, value: string | undefined) => {
		if (value !== undefined && !root.hasAttribute(name)) root.setAttribute(name, value);
	};
	if (texts.missing !== undefined) put('missingCaption', encodeEscapes(String(texts.missing)));
	if (texts.showMissing === false) put('showMissing', '0');
	if (texts.error === undefined) return;
	if (texts.error !== null) put('errorCaption', encodeEscapes(String(texts.error)));
	put('showError', '1');
}

/** Turns a computed value into what its cell shows. */
export function pivotCellText(
	pivot: Pick<PivotTable, 'cellTexts'>,
): (value: CellValue) => CellValue {
	const texts = pivot.cellTexts;
	if (!texts) return (value) => value;
	const missing = texts.showMissing === false ? 0 : (texts.missing ?? null);
	const { error } = texts;
	return (value) =>
		value === null ? missing : error !== undefined && isCellError(value) ? error : value;
}

/** The text as the number it spells, when it spells one. */
const numberOf = (text: string | number | null | undefined): number | undefined =>
	typeof text === 'string' && /^-?\d{1,15}(?:\.\d{1,15})?$/.test(text) ? Number(text) : undefined;

/**
 * The texts to try against the saved cells: as they are, then a text that spells a number as that
 * number. Only the cells say which of them the file has.
 */
export function cellTextForms(texts: PivotCellTexts | undefined): (PivotCellTexts | undefined)[] {
	const missing = numberOf(texts?.missing);
	const error = numberOf(texts?.error);
	const forms: (PivotCellTexts | undefined)[] = [texts];
	if (missing !== undefined) forms.push({ ...texts, missing });
	if (error !== undefined) forms.push({ ...texts, error });
	if (missing !== undefined && error !== undefined) forms.push({ ...texts, missing, error });
	return forms;
}
