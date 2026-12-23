import { expect, it } from 'vitest';
import {
	createDocument,
	createListDefinition,
	resolveNumberingLevel,
	stylesForApply,
} from 'ooxml-core/docx';
import { modelToDoc } from './model-adapter';
import { withStyleCatalogs } from './style-catalog-state';

/** The document as it is once someone else applied the style List Number in theirs. */
function sent() {
	const model = createDocument();
	const catalogs = stylesForApply({}, undefined, 'ListNumber')!;
	const doc = modelToDoc(model);
	return doc.type.create({ ...doc.attrs, styleCatalogs: catalogs }, doc.content);
}
const bullet = { level: 0, start: 1, numFmt: 'bullet' as const, lvlText: '•' };

it('numbers a list style of a co-author by its own list, not by one of this document', () => {
	const doc = sent();
	const { catalog, numId } = createListDefinition(undefined, [bullet]);
	const model = { ...createDocument(), numberingCatalog: catalog };
	const next = withStyleCatalogs(model, doc);
	const { numbering } = next.paragraphStyles!.styles.ListNumber!;
	expect(numbering!.numId).not.toBe(numId);
	const markOf = (id: number) => resolveNumberingLevel(next.numberingCatalog!, String(id), 0);
	expect(markOf(numbering!.numId)).toMatchObject({ numFmt: 'decimal' });
	expect(markOf(numId)).toMatchObject({ lvlText: '•' });
	const again = withStyleCatalogs(next, doc);
	expect(again.numberingCatalog).toBe(next.numberingCatalog);
	expect(again.paragraphStyles!.styles.ListNumber!.numbering).toEqual(numbering);
});

it('leaves a list style without numbers when what came with it is no list', () => {
	const doc = sent();
	const { styleCatalogs } = doc.attrs;
	const broken = { nums: { '1': { id: '1', abstractNumId: '0' } }, abstractNums: {}, warnings: [] };
	const { catalog } = createListDefinition(undefined, [bullet]);
	const next = withStyleCatalogs(
		{ ...createDocument(), numberingCatalog: catalog },
		doc.type.create(
			{ ...doc.attrs, styleCatalogs: { ...styleCatalogs, numberingToInstall: broken } },
			doc.content,
		),
	);
	expect(next.numberingCatalog).toBe(catalog);
	expect(next.paragraphStyles!.styles.ListNumber).not.toHaveProperty('numbering');
});
