// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Writes the table and cell properties the main patchers leave alone: a floating table's position
// (`w:tblpPr`, `w:tblOverlap`) and the cell flags `w:noWrap` and `w:hideMark`, so a tracked
// property change can restore them.
import { orderChildren } from './element-order';
import type { Table, TableCell } from './model';
import type { TableFloatingPosition } from './table-model';
import { CELL_ORDER, TABLE_ORDER } from './write-table-properties';
import { CELL_WRITTEN, patchWrittenProperties, TABLE_WRITTEN } from './table-written-properties';
import { children, first, makeW, WORD_NS, type XmlDocument, type XmlElement } from './xml';

const POSITION: readonly [keyof TableFloatingPosition, string][] = [
	['leftFromTextTwips', 'leftFromText'],
	['rightFromTextTwips', 'rightFromText'],
	['topFromTextTwips', 'topFromText'],
	['bottomFromTextTwips', 'bottomFromText'],
	['verticalAnchor', 'vertAnchor'],
	['horizontalAnchor', 'horzAnchor'],
	['xAlign', 'tblpXSpec'],
	['xTwips', 'tblpX'],
	['yAlign', 'tblpYSpec'],
	['yTwips', 'tblpY'],
];

function propertiesOf(doc: XmlDocument, owner: XmlElement, local: string): XmlElement {
	const existing = first(owner, local);
	if (existing) return existing;
	const created = makeW(doc, local);
	owner.insertBefore(created, owner.firstChild);
	return created;
}

function dropEmpty(owner: XmlElement, props: XmlElement): void {
	if (!Array.from(props.childNodes).some((node) => node.nodeType === 1) && !props.attributes.length)
		owner.removeChild(props);
}

/** Brings `w:tblpPr` and `w:tblOverlap` to `table.floating` when it differs from `base`. */
export function patchTableFloating(
	doc: XmlDocument,
	node: XmlElement,
	next: Table['floating'],
	base: Table['floating'],
): void {
	if (JSON.stringify(next ?? null) === JSON.stringify(base ?? null)) return;
	const props = propertiesOf(doc, node, 'tblPr');
	for (const name of ['tblpPr', 'tblOverlap'])
		for (const old of children(props, name)) props.removeChild(old);
	if (next) {
		const position = makeW(doc, 'tblpPr');
		for (const [key, attribute] of POSITION)
			if (next[key] !== undefined)
				position.setAttributeNS(WORD_NS, `w:${attribute}`, String(next[key]));
		props.appendChild(position);
		if (next.allowOverlap !== undefined) {
			const overlap = makeW(doc, 'tblOverlap');
			overlap.setAttributeNS(WORD_NS, 'w:val', next.allowOverlap ? 'overlap' : 'never');
			props.appendChild(overlap);
		}
	}
	orderChildren(props, TABLE_ORDER);
	dropEmpty(node, props);
}

/** Brings the `w:tblPr` children the model keeps as written to the table's values. */
export function patchTableWritten(doc: XmlDocument, node: XmlElement, next: Table, base?: Table) {
	patchWrittenProperties(
		doc,
		node,
		'tblPr',
		TABLE_ORDER,
		TABLE_WRITTEN,
		next.writtenProperties,
		base?.writtenProperties,
	);
}

/**
 * Brings the on/off cell flags `w:noWrap` and `w:hideMark`, and the children kept as written
 * (`w:tcFitText`), to the cell's values.
 */
export function patchCellFlags(
	doc: XmlDocument,
	tc: XmlElement,
	next: Pick<TableCell, 'noWrap' | 'hideMark' | 'writtenProperties'>,
	base: Pick<TableCell, 'noWrap' | 'hideMark' | 'writtenProperties'> | undefined,
): void {
	patchWrittenProperties(
		doc,
		tc,
		'tcPr',
		CELL_ORDER,
		CELL_WRITTEN,
		next.writtenProperties,
		base?.writtenProperties,
	);
	for (const name of ['noWrap', 'hideMark'] as const) {
		if (next[name] === base?.[name]) continue;
		const props = propertiesOf(doc, tc, 'tcPr');
		for (const old of children(props, name)) props.removeChild(old);
		if (next[name] !== undefined) {
			const flag = makeW(doc, name);
			if (!next[name]) flag.setAttributeNS(WORD_NS, 'w:val', '0');
			props.appendChild(flag);
		}
		orderChildren(props, CELL_ORDER);
		dropEmpty(tc, props);
	}
}
