import type { VisioPackage } from './package';
import { related, visioXml } from './parts';
import { attribute, children } from './sheet';
import type { VisioFormulaReference } from './formula';

/**
 * What a formula needs to read another page or the document: the page names `Pages[name]!` resolves
 * against, and the sheets (page and document) that sit outside the page contents being edited.
 */
export interface VisioRecalculationContext {
	/** Lower-case Name and NameU of each page, mapped to its ID; `null` when two pages share one. */
	pageNames: ReadonlyMap<string, string | null>;
	/** The PageSheet of each page, as stored in the pages part (read as inputs, never rewritten). */
	pageSheets: ReadonlyMap<string, Element>;
	/** The DocumentSheet of the drawing (read as inputs, never rewritten). */
	documentSheet?: Element;
}

/** The pseudo page the document sheet is indexed under. */
export const DOCUMENT_PAGE = '\u0001document';

const contexts = new WeakMap<object, VisioRecalculationContext>();
/** Remember the context of one set of page roots (or of one cell index built from them). */
export const setVisioRecalculationContext = (
	target: object,
	context: VisioRecalculationContext,
): void => void contexts.set(target, context);
export const visioRecalculationContext = (target: object): VisioRecalculationContext | undefined =>
	contexts.get(target);

/** Page names come from the pages part, the document sheet from the document part. */
export function createVisioRecalculationContext(
	pages: Element,
	document?: Element,
): VisioRecalculationContext {
	const pageNames = new Map<string, string | null>();
	const pageSheets = new Map<string, Element>();
	for (const page of children(pages, 'Page')) {
		const id = attribute(page, 'ID');
		if (!id) continue;
		for (const name of ['Name', 'NameU']) {
			const value = attribute(page, name)?.toLowerCase();
			if (value === undefined) continue;
			const known = pageNames.get(value);
			pageNames.set(value, known === undefined || known === id ? id : null);
		}
		const sheet = children(page, 'PageSheet')[0];
		if (sheet) pageSheets.set(id, sheet);
	}
	const documentSheet = document ? children(document, 'DocumentSheet')[0] : undefined;
	return { pageNames, pageSheets, ...(documentSheet ? { documentSheet } : {}) };
}

const key = (cell: { pageId: string; shapeId: string; cell: string }) =>
	`${cell.pageId}\0${cell.shapeId}\0${cell.cell.toLowerCase()}`;

/** A reference to another page or the document that cannot be followed here. */
export class UnresolvedReference extends Error {}

/** The cell key a reference reads, from the cell that holds it. */
export function referenceKey(
	reference: VisioFormulaReference,
	owner: { pageId: string; shapeId: string },
	context: VisioRecalculationContext | undefined,
): string {
	if (reference.sheet === 'doc') {
		if (!context?.documentSheet)
			throw new UnresolvedReference('The document sheet is not available.');
		return key({ pageId: DOCUMENT_PAGE, shapeId: '', cell: reference.cell });
	}
	let pageId = owner.pageId;
	if (reference.page !== undefined) {
		const found = context?.pageNames.get(reference.page.toLowerCase());
		if (!found) throw new UnresolvedReference(`Page "${reference.page}" cannot be resolved.`);
		pageId = found;
	}
	return key({
		pageId,
		shapeId: reference.sheet === 'page' ? '' : (reference.shapeId ?? owner.shapeId),
		cell: reference.cell,
	});
}

const QUALIFIER = /Pages\s*\[([^\]]*)\]|TheDoc\s*!/gi;

/** What the formulas under `root` read outside their own page. Cheap: no parsing. */
export function crossPageReads(
	root: Element,
): { pages: Set<string>; document: boolean } | undefined {
	let result: { pages: Set<string>; document: boolean } | undefined;
	const stack: Element[] = [root];
	while (stack.length) {
		const node = stack.pop()!;
		const formula = node.getAttribute('F');
		if (formula && QUALIFIER.test(formula)) {
			QUALIFIER.lastIndex = 0;
			for (let match = QUALIFIER.exec(formula); match; match = QUALIFIER.exec(formula)) {
				result ??= { pages: new Set(), document: false };
				if (match[1] !== undefined) result.pages.add(match[1].trim().toLowerCase());
				else result.document = true;
			}
		}
		for (let child = node.firstChild; child; child = child.nextSibling)
			if (child.nodeType === 1) stack.push(child as Element);
	}
	return result;
}

/** Let recalculations over `roots` resolve other pages and the document, as Visio does. */
export async function registerVisioRecalculationContext(
	pkg: VisioPackage,
	roots: ReadonlyMap<string, Element>,
): Promise<void> {
	const documentPart = await related(pkg, '', 'document');
	const pagesPart = documentPart && (await related(pkg, documentPart, 'pages', false));
	if (!documentPart || !pagesPart) return;
	setVisioRecalculationContext(
		roots,
		createVisioRecalculationContext(
			await visioXml(pkg, pagesPart, 'Pages'),
			await visioXml(pkg, documentPart, 'VisioDocument'),
		),
	);
}
