/** OMML compatibility tree: attributes use `@_`, text uses `#text`. */
export type OmmlNode = Record<string, unknown>;

/** Retain the established encoded key spelling when returning legacy object trees. */
export function orderedXmlKey(baseName: string, order: number): string {
	return `${baseName}#pptx-order-${order}`;
}

/** Accept both the legacy spelling and the neutral DOM adapter's ordered keys. */
export function stripXmlOrderSuffix(tagName: string): string {
	return tagName.split(/#(?:pptx|math)-order-/u, 1)[0] ?? tagName;
}

/**
 * An attribute of Office Math. The DOM adapter and the converters leave its prefix out; a tree of
 * the PowerPoint reader keeps the name of the file (`m:val`).
 */
export function mathAttribute(node: OmmlNode | undefined, name: string): unknown {
	return node?.[`@_${name}`] ?? node?.[`@_m:${name}`];
}

/** Elements whose properties Office gives a control-character format (`m:ctrlPr`). */
export const STRUCTURES: ReadonlySet<string> = new Set([
	'm:acc',
	'm:bar',
	'm:borderBox',
	'm:box',
	'm:d',
	'm:eqArr',
	'm:f',
	'm:func',
	'm:groupChr',
	'm:limLow',
	'm:limUpp',
	'm:m',
	'm:nary',
	'm:phant',
	'm:rad',
	'm:sPre',
	'm:sSub',
	'm:sSubSup',
	'm:sSup',
]);
