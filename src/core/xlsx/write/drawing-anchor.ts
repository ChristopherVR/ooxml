// The anchor of a drawing as markup. Apart from the writer, which a shared workbook does not need.
import type { DrawingAnchor, DrawingPlacement } from '../model';

export const marker = (name: string, m: DrawingAnchor['from']) =>
	`<xdr:${name}><xdr:col>${m.col}</xdr:col><xdr:colOff>${Math.round(m.colOffset)}</xdr:colOff><xdr:row>${m.row}</xdr:row><xdr:rowOff>${Math.round(m.rowOffset)}</xdr:rowOff></xdr:${name}>`;

export function anchorXml(
	anchor: DrawingAnchor,
	content: string,
	editAs?: string,
	{ locked, printed }: DrawingPlacement = {},
): string {
	const client = `<xdr:clientData${locked === false ? ' fLocksWithSheet="0"' : ''}${printed === false ? ' fPrintsWithSheet="0"' : ''}/>`;
	if (anchor.to)
		return `<xdr:twoCellAnchor${editAs ? ` editAs="${editAs}"` : ''}>${marker('from', anchor.from)}${marker('to', anchor.to)}${content}${client}</xdr:twoCellAnchor>`;
	const ext = anchor.ext ?? { cx: 914400, cy: 914400 };
	return `<xdr:oneCellAnchor>${marker('from', anchor.from)}<xdr:ext cx="${Math.round(ext.cx)}" cy="${Math.round(ext.cy)}"/>${content}${client}</xdr:oneCellAnchor>`;
}
