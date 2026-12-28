import { inheritedFormula, type FormattingRowSources } from './edit-formatting-rows';
import { attribute } from './sheet';
import type { TextRowMarker } from './text-row-order';

export type TextRowSection = 'Character' | 'Paragraph' | 'Tabs';
export const TEXT_ROW_MARKER: Readonly<Record<TextRowSection, TextRowMarker>> = {
	Character: 'cp',
	Paragraph: 'pp',
	Tabs: 'tp',
};
/**
 * Every cell Visio 16 writes in a text row after the first, with the value of a cell that neither
 * the row nor a master or style has (`partial-formats-native.md`). Without them Visio reads zero: a
 * font scale of zero draws the letters on top of each other.
 */
export const ROW_CELLS: Readonly<
	Record<TextRowSection, readonly (readonly [string, string, string?])[]>
> = {
	Character: [
		['Font', 'Calibri'],
		['Color', '0'],
		['Style', '0'],
		['Case', '0'],
		['Pos', '0'],
		['FontScale', '1'],
		['Size', String(12 / 72), 'PT'],
		['DblUnderline', '0'],
		['Overline', '0'],
		['Strikethru', '0'],
		['DoubleStrikethrough', '0'],
		['Letterspace', '0'],
		['ColorTrans', '0'],
		['AsianFont', '0'],
		['ComplexScriptFont', '0'],
		['ComplexScriptSize', '-1'],
		['LangID', 'en-US'],
	],
	Paragraph: [
		['IndFirst', '0'],
		['IndLeft', '0'],
		['IndRight', '0'],
		['SpLine', '-1.2'],
		['SpBefore', '0'],
		['SpAfter', '0'],
		['HorzAlign', '0'],
		['Bullet', '0'],
		['BulletStr', ''],
		['BulletFont', '0'],
		['BulletFontSize', '-1'],
		['TextPosAfterBullet', '0'],
		['Flags', '0'],
	],
	Tabs: [],
};
/** What this package shows for a cell that row zero does not have either. */
const ROW_ZERO: Readonly<Record<string, string>> = {
	Font: 'Arial',
	Size: String(10 / 72),
	HorzAlign: '1',
};

/** A formula that names another shape. */
export const OTHER_SHEET = /\bSheet\.\d+!/i;

/** The cells of row `index` as Visio saves a row after the first: all of them, none inherited. */
export function completeTextRow(
	owner: Element,
	section: TextRowSection,
	rows: FormattingRowSources,
	index: string,
): Element[] {
	const row = rows.has(index) ? index : '0';
	const cells = rows.get(row);
	const result: Element[] = [];
	for (const cell of cells?.values() ?? []) {
		const copy = cell.cloneNode(true) as Element;
		if (attribute(cell, 'F') === 'Inh') {
			const formula = inheritedFormula(cell);
			if (formula === undefined) copy.removeAttribute('F');
			else copy.setAttribute('F', formula);
		}
		result.push(copy);
	}
	for (const [name, value, unit] of ROW_CELLS[section]) {
		if (cells?.has(name)) continue;
		const cell = owner.ownerDocument!.createElementNS(owner.namespaceURI, 'Cell');
		cell.setAttribute('N', name);
		cell.setAttribute('V', (row === '0' ? ROW_ZERO[name] : undefined) ?? value);
		if (unit) cell.setAttribute('U', unit);
		result.push(cell);
	}
	return result;
}
