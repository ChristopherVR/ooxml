import type { Table } from './model';
import { isStJcTable } from './generated/wml-simple-types';
import { enumValue } from './parse-diagnostics';
import { first, getW, type XmlElement } from './xml';

/**
 * `w:tblPr/w:jc` as the exact value and the side it means. Word reads `left` and `start` alike as the
 * side where the rows start, the right one in a table with `w:bidiVisual`, and `right` and `end` as
 * the other (Word 16, __fixtures__/table-right-to-left).
 */
export function readTableJustification(
	tblPr: XmlElement | undefined,
): Pick<Table, 'justification' | 'alignment'> {
	const justification = enumValue(isStJcTable, getW(first(tblPr, 'jc'), 'val'), 'w:tblPr/w:jc');
	if (!justification) return {};
	const alignment =
		justification === 'start' ? 'left' : justification === 'end' ? 'right' : justification;
	return { justification, alignment };
}
