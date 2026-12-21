/** Writes a table cell's bevel (`a:tcPr/a:cell3D`, CT_Cell3D, ECMA-376 21.1.3.1). */
import type { PptxTableCell3D, PptxTableCellStyle, XmlObject } from '../../types';
import { ensureXmlChildOrCreate } from '../../utils/xml-access';
import { reorderObjectKeys } from '../../utils/xml-reorder';
import { applyCell3DStyle } from '../builders/table-cell-3d-helpers';

const CELL_3D_ORDER = ['a:bevel', 'a:lightRig', 'a:extLst'];

function same(a: PptxTableCell3D | undefined, b: PptxTableCell3D | undefined): boolean {
	return (
		a?.material === b?.material &&
		a?.bevelPreset === b?.bevelPreset &&
		a?.bevelWidth === b?.bevelWidth &&
		a?.bevelHeight === b?.bevelHeight &&
		a?.lightRig === b?.lightRig &&
		a?.lightRigDirection === b?.lightRigDirection
	);
}

function setAttribute(node: XmlObject, name: string, value: string | undefined): void {
	if (value === undefined) delete node[name];
	else node[name] = value;
}

/** Write `style.cell3D`; a cell whose bevel is as it was read keeps its markup. */
export function writeCell3D(tcPr: XmlObject, style: PptxTableCellStyle, emuPerPx: number): void {
	const read: PptxTableCellStyle = {};
	applyCell3DStyle(tcPr, read, { emuPerPx } as Parameters<typeof applyCell3DStyle>[2]);
	const next = style.cell3D;
	if (same(read.cell3D, next)) return;
	if (!next) {
		delete tcPr['a:cell3D'];
		return;
	}
	const node = ensureXmlChildOrCreate(tcPr, 'a:cell3D');
	const px = (value: number | undefined) =>
		value === undefined ? undefined : String(Math.round(value * emuPerPx));
	setAttribute(node, '@_prstMaterial', next.material);
	// `a:bevel` is required.
	const bevel = ensureXmlChildOrCreate(node, 'a:bevel');
	setAttribute(bevel, '@_w', px(next.bevelWidth));
	setAttribute(bevel, '@_h', px(next.bevelHeight));
	setAttribute(bevel, '@_prst', next.bevelPreset);
	if (next.lightRig && next.lightRigDirection) {
		const rig = ensureXmlChildOrCreate(node, 'a:lightRig');
		rig['@_rig'] = next.lightRig;
		rig['@_dir'] = next.lightRigDirection;
	} else {
		delete node['a:lightRig'];
	}
	tcPr['a:cell3D'] = reorderObjectKeys(node, CELL_3D_ORDER);
}
