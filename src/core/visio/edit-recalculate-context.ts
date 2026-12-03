import type { VisioPackage } from './package';
import { related, visioXml } from './parts';
import { attribute, children } from './sheet';
import { readPageQualifier } from './formula-page-qualifier';
import type { VisioFormulaReference } from './formula';

/**
 * What a formula needs to read another page or the document: the page names `Pages[name]!` resolves
 * against, and the sheets (page and document) that sit outside the page contents being edited.
 */
export interface VisioRecalculationContext {
	/** Lower-case NameU of each page (what stored formulas use), mapped to its ID; `null` if shared. */
	pageNamesU: ReadonlyMap<string, string | null>;
	/** Lower-case Name of each page, tried when no NameU matches; `null` if shared. */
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
	const pageNamesU = new Map<string, string | null>();
	const pageNames = new Map<string, string | null>();
	const pageSheets = new Map<string, Element>();
	const add = (names: Map<string, string | null>, name: string | undefined, id: string) => {
		if (name === undefined) return;
		const value = name.toLowerCase();
		const known = names.get(value);
		names.set(value, known === undefined || known === id ? id : null);
	};
	for (const page of children(pages, 'Page')) {
		const id = attribute(page, 'ID');
		if (!id) continue;
		add(pageNamesU, attribute(page, 'NameU'), id);
		add(pageNames, attribute(page, 'Name'), id);
		const sheet = children(page, 'PageSheet')[0];
		if (sheet) pageSheets.set(id, sheet);
	}
	const documentSheet = document ? children(document, 'DocumentSheet')[0] : undefined;
	return { pageNamesU, pageNames, pageSheets, ...(documentSheet ? { documentSheet } : {}) };
}

/** The page a `Pages[name]` qualifier names: by NameU first, as stored formulas do, then by Name. */
export function resolveVisioPage(
	context: VisioRecalculationContext | undefined,
	name: string,
): string | undefined {
	if (!context) return undefined;
	const lower = name.toLowerCase();
	const universal = context.pageNamesU.get(lower);
	if (universal !== undefined) return universal ?? undefined;
	return context.pageNames.get(lower) ?? undefined;
}

/** A reference to another page or the document that cannot be followed here. */
export class UnresolvedReference extends Error {}

const key = (cell: { pageId: string; shapeId: string; cell: string }) =>
	`${cell.pageId}\0${cell.shapeId}\0${cell.cell.toLowerCase()}`;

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
		const found = resolveVisioPage(context, reference.page);
		if (!found) throw new UnresolvedReference(`Page "${reference.page}" cannot be resolved.`);
		pageId = found;
	}
	return key({
		pageId,
		shapeId: reference.sheet === 'page' ? '' : (reference.shapeId ?? owner.shapeId),
		cell: reference.cell,
	});
}

export interface CrossPageReads {
	pages: Set<string>;
	document: boolean;
}

/** A longer formula cannot be parsed, so it names nothing a recalculation could follow. */
const MAX_FORMULA = 8192;

/** Whether a formula may name another page or the document; one too long to read may. */
export const namesOtherSheet = (formula: string | null): boolean =>
	!!formula && (formula.length > MAX_FORMULA || /pages\s*\[|thedoc\s*!/i.test(formula));

/**
 * What the formulas under `root` read outside their own page, by a linear textual scan with no
 * parsing. Page names are lower-cased. `into` accumulates across several roots (a page and its sheet).
 */
export function crossPageReads(
	root: Element,
	check?: () => void,
	into?: CrossPageReads,
): CrossPageReads | undefined {
	let result = into;
	const stack: Element[] = [root];
	while (stack.length) {
		check?.();
		const node = stack.pop()!;
		const formula = node.getAttribute('F');
		if (formula && formula.length <= MAX_FORMULA && formula.length > 6) {
			const lower = formula.toLowerCase();
			for (let at = lower.indexOf('pages'); at >= 0; at = lower.indexOf('pages', at + 5)) {
				const qualifier = readPageQualifier(formula, at);
				if (qualifier)
					(result ??= { pages: new Set(), document: false }).pages.add(
						qualifier.name.toLowerCase(),
					);
			}
			for (let at = lower.indexOf('thedoc'); at >= 0; at = lower.indexOf('thedoc', at + 6)) {
				let end = at + 6;
				while ([32, 9, 10, 13].includes(lower.charCodeAt(end))) end++;
				if (lower.charCodeAt(end) === 33)
					(result ??= { pages: new Set(), document: false }).document = true;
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
