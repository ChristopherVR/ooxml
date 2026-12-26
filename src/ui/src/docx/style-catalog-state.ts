import { withInstalledLists, type DocumentModel, type StyleCatalogs } from 'ooxml-core/docx';
import type { Node } from 'prosemirror-model';

type ParagraphStyles = NonNullable<DocumentModel['paragraphStyles']>;

/** `catalog` with the lists that have another number here, or are none, under the numbers of here. */
function renumbered(
	catalog: ParagraphStyles,
	numIds: ReadonlyMap<number, number | undefined>,
): ParagraphStyles {
	const styles = Object.entries(catalog.styles).map(([id, style]) => {
		const { numbering, ...rest } = style;
		if (!numbering || !numIds.has(numbering.numId)) return [id, style] as const;
		const numId = numIds.get(numbering.numId);
		return [
			id,
			numId === undefined ? rest : { ...rest, numbering: { ...numbering, numId } },
		] as const;
	});
	return { ...catalog, styles: Object.fromEntries(styles) };
}

/** Catalog changes are root attributes so undo and redo restore the whole edit atomically. */
export function withStyleCatalogs(model: DocumentModel, doc: Pick<Node, 'attrs'>): DocumentModel {
	const change:
		| (StyleCatalogs & { numberingToInstall?: DocumentModel['numberingCatalog'] })
		| null = doc.attrs.styleCatalogs;
	if (!change) return model;
	const { numberingToInstall, ...catalogs } = change;
	if (numberingToInstall) {
		const { catalog, numIds } = withInstalledLists(model.numberingCatalog, numberingToInstall);
		if (catalog && catalog !== model.numberingCatalog)
			model = { ...model, numberingCatalog: catalog };
		if (catalogs.paragraphStyles && numIds.size)
			catalogs.paragraphStyles = renumbered(catalogs.paragraphStyles, numIds);
	}
	if (
		catalogs.paragraphStyles === model.paragraphStyles &&
		catalogs.characterStyles === model.characterStyles &&
		catalogs.tableStyles === model.tableStyles
	)
		return model;
	const { paragraphStyles: _p, characterStyles: _r, tableStyles: _t, ...rest } = model;

	// List commands maintain heading-to-list associations independently of style authoring.
	const paragraphStyles = catalogs.paragraphStyles;
	const current = model.paragraphStyles;
	if (!paragraphStyles || !current) return { ...rest, ...catalogs };
	let styles = paragraphStyles.styles;
	// Undo reverts paragraph assignment, but Word retains built-in list definitions.
	for (const [id, retained] of Object.entries(current.styles)) {
		if (!/^ListNumber[2-5]?$/u.test(id) || styles[id] || !retained.numbering) continue;
		const num = model.numberingCatalog?.nums[String(retained.numbering.numId)];
		if (
			num &&
			model.numberingCatalog?.abstractNums[num.abstractNumId]?.levels[0]?.paragraphStyleId === id
		) {
			if (styles === paragraphStyles.styles) styles = { ...styles };
			styles[id] = retained;
		}
	}

	for (const [id, style] of Object.entries(paragraphStyles.styles)) {
		const existing = current.styles[id];
		if (!existing || existing.numbering === style.numbering) continue;
		if (styles === paragraphStyles.styles) styles = { ...styles };
		const { numbering: _numbering, ...rest } = style;
		styles[id] = { ...rest, ...(existing.numbering && { numbering: existing.numbering }) };
	}
	return {
		...rest,
		...catalogs,
		paragraphStyles:
			styles === paragraphStyles.styles ? paragraphStyles : { ...paragraphStyles, styles },
	};
}
