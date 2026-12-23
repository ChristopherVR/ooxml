// Which lists text that is put into a document can name. It can come from anywhere: another document,
// the same file before it was shared, a building block made for another room. A number that means
// nothing here would stay without marks until somebody's list gets it, and join that.
import type { DocumentModel } from 'ooxml-core/docx';
import type { Node } from 'prosemirror-model';

/**
 * Whether `numId` stands for the same here as where the text comes from, as far as anyone can tell:
 * no list, one that `model` defines, or one that the text here names without a definition. In a
 * shared document only the opened file counts for that: what others wrote since does not.
 */
export function knownLists(
	{ numberingCatalog }: Pick<DocumentModel, 'numberingCatalog'>,
	doc: Node,
): (numId: number | null | undefined) => boolean {
	const nums = numberingCatalog?.nums ?? {};
	let named: Set<string> | undefined;
	const namedHere = () => {
		if (named) return named;
		named = new Set(numberingCatalog?.shared);
		if (!numberingCatalog?.shared)
			doc.descendants(({ attrs }) => void (attrs.numId && named!.add(String(attrs.numId))));
		return named;
	};
	return (numId) => !numId || Object.hasOwn(nums, String(numId)) || namedHere().has(String(numId));
}
