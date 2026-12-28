import { isRecalculatedSheetCell } from './edit-sheet-formula';
import { attribute, children } from './sheet';
import { editableVisioPageRoots } from './edit-page-roots';
import { executableCellFormula, inertDoubleClickFormula } from './cell-formula';
import { analyzeVisioFormula, parseVisioFormula, type VisioFormulaReference } from './formula';
import { unquotedVisioFormula } from './formula-source';
import { redirectsToItsCells } from './edit-formatting-lookups';
import { fail } from './package-common';
import type { VisioPackage } from './package';
import { visioGlueTriggerTarget, visioPointGlueTarget } from './edit-connector-glue';
import { textSizeFormula } from './edit-text-size-formula';
import { recalculateVisioCells } from './edit-recalculate';
import {
	createVisioRecalculationContext,
	DOCUMENT_PAGE,
	resolveVisioPage,
} from './edit-recalculate-context';
import { editMaxCells } from './memory-budget';
import { related } from './parts';
import { pageFormulaContexts } from './edit-page-formulas';

/**
 * Functions of stencil masters, such as Visio's org chart shapes, that read no more than their
 * arguments, the shape's own text or the theme, or that run only when the user asks. The analysis
 * calls them dynamic, but none of them finds a page setting the formula does not name.
 */
const NAMES_WHAT_IT_READS = new Set(
	`DEPENDSON DOCMD GETREF LOCALFORMULAEXISTS LUM MSOSHADE OPENTEXTWIN RUNADDON RUNADDONWARGS SETATREF
	SETATREFEVAL SETATREFEXPR SETF SHAPETEXT TEXTHEIGHT TEXTWIDTH THEMEPROP THEMEVAL _WALKGLUE
	_XFTRIGGER`.split(/\s+/),
);

/** The changed cells that page formulas read, in lower case.
 * Only numeric page dependencies in the recalculation index can be refreshed.
 * Inherited and unplaced formulas still require the original page settings. */
function readPageCells(
	roots: ReadonlyMap<string, Element>,
	pagesPart: string,
	context: ReturnType<typeof createVisioRecalculationContext>,
	pagePaths: ReadonlyMap<string, string>,
	/** The page whose sheet changes, or `DOCUMENT_PAGE` for the sheet of the drawing. */
	pageId: string,
	documentPath: string,
	changed: readonly string[],
	/** The changed cells themselves: their old formulas go with the edit. */
	replaced: ReadonlySet<Element>,
	check: () => void,
): ReadonlySet<string> {
	const read = new Set<string>();
	const keys = new Set(changed.map((name) => name.toLowerCase()));
	const paths = new Map([...pagePaths].map(([id, path]) => [path, id]));
	const jumpDecorationOnly = changed.every((name) =>
		/^(LineJumpCode|LineJumpStyle|PageLineJumpDir[XY]|LineJumpFactor[XY])$/.test(name),
	);
	for (const [path, root] of roots) {
		// The shapes the page's Connect rows name, listed once for all its formulas.
		let glued: Set<string | undefined> | undefined;
		const connects = (id: string) =>
			(glued ??= new Set(
				children(root, 'Connects').flatMap((connections) =>
					children(connections, 'Connect').map((connection) => attribute(connection, 'FromSheet')),
				),
			)).has(id);
		for (const node of [root, ...Array.from(root.getElementsByTagName('*'))]) {
			check();
			if (replaced.has(node)) continue;
			const formula = executableCellFormula(attribute(node, 'F'));
			if (!formula) continue;
			const code = unquotedVisioFormula(formula);
			const name = attribute(node, 'N') ?? '';
			if (inertDoubleClickFormula(name, formula)) continue;
			// These exact native connector trigger/routing formulas retained all caches in the
			// owned fixed-page corpus. Broader routing functions are not authorized here.
			const owner = node.parentNode as Element | null,
				container = owner?.parentNode as Element | null;
			const ownerId = attribute(owner ?? undefined, 'ID');
			const connected = () =>
				ownerId &&
				/^[1-9]\d{0,9}$/.test(ownerId) &&
				owner?.localName === 'Shape' &&
				owner.namespaceURI === root.namespaceURI &&
				(!attribute(owner, 'Type') || attribute(owner, 'Type') === 'Shape') &&
				!owner.hasAttribute('MasterShape') &&
				!children(owner, 'Shapes').length &&
				['BeginX', 'BeginY', 'EndX', 'EndY'].every(
					(name) =>
						children(owner, 'Cell').filter((cell) => attribute(cell, 'N') === name).length === 1,
				) &&
				container?.localName === 'Shapes' &&
				container.parentNode === root &&
				connects(ownerId);
			const nativeGlue =
				paths.has(path) &&
				node.localName === 'Cell' &&
				node.namespaceURI === root.namespaceURI &&
				((/^(BeginX|BeginY|EndX|EndY)$/.test(name) &&
					// The point itself is scanned with the shape that has it.
					(!!visioPointGlueTarget(formula) ||
						/^\s*_WALKGLUE\((?:BegTrigger,EndTrigger|EndTrigger,BegTrigger),WalkPreference\)\s*$/i.test(
							code,
						))) ||
					(/^(BegTrigger|EndTrigger)$/.test(name) &&
						/^\s*_XFTRIGGER\(Sheet\.[1-9]\d*!EventXFMod\)\s*$/i.test(code))) &&
				connected();
			// Unglued native master instances keep self-transform notifications. Jump
			// decorations do not alter their endpoints or transform caches.
			const nativeJumpTrigger =
				jumpDecorationOnly &&
				paths.has(path) &&
				node.localName === 'Cell' &&
				node.namespaceURI === root.namespaceURI &&
				/^(BegTrigger|EndTrigger)$/.test(name) &&
				owner?.localName === 'Shape' &&
				owner.namespaceURI === root.namespaceURI &&
				container?.localName === 'Shapes' &&
				container.parentNode === root &&
				!!ownerId &&
				visioGlueTriggerTarget(formula) === ownerId;
			// Native connector text controls read only the named local cells/text, never a page
			// setting; every referenced formula elsewhere in the package still passes this same
			// dependency scan.
			const nativeText =
				node.localName === 'Cell' &&
				node.namespaceURI === root.namespaceURI &&
				((/^(TxtPinX|TxtPinY)$/.test(name) &&
					/^\s*SETATREF\(Controls\.TextPosition(?:\.Y)?\)\s*$/i.test(formula)) ||
					(!/ThePage\s*!|Pages\s*\[/i.test(code) && !!textSizeFormula(formula)) ||
					(name === 'XCon' &&
						/^\s*IF\(OR\(STRSAME\(SHAPETEXT\(TheText\),""\),HideText\),5,0\)\s*$/i.test(formula)));
			if (nativeGlue || nativeJumpTrigger || nativeText) continue;
			let references: readonly VisioFormulaReference[] = [];
			let dynamic = false;
			try {
				const analysis = analyzeVisioFormula(formula, { qualified: true, onStep: check });
				// `SETF` may name its target in a string, so strings count here.
				dynamic =
					analysis.dynamic &&
					// `SETATREF(cell)` reads the cell it names, which is among the references.
					!redirectsToItsCells(parseVisioFormula(formula, { qualified: true })) &&
					!(
						/^visio\/masters\//i.test(path) &&
						analysis.dynamicCalls.every((call) => NAMES_WHAT_IT_READS.has(call)) &&
						!/ThePage|TheDoc|Pages\s*\[/i.test(formula) &&
						!(formula.match(/\w+/g) ?? []).some((word) => keys.has(word.toLowerCase()))
					);
				references = analysis.references;
			} catch {
				check();
				dynamic = true;
			}
			if (dynamic)
				fail(
					'EDIT_UNSUPPORTED_PAGE_SIZE_DEPENDENCY',
					`Dynamic or unknown page-size dependencies cannot be safely refreshed (${path}, ${name}).`,
				);
			let local = paths.get(path);
			if (path === pagesPart) {
				let ancestor: Node | null = node;
				while (ancestor && (ancestor as Element).localName !== 'Page')
					ancestor = ancestor.parentNode;
				local = ancestor ? attribute(ancestor as Element, 'ID') : undefined;
			}
			for (const ref of references) {
				if (!keys.has(ref.cell.toLowerCase()) || ref.shapeId) continue;
				const own = pageId === DOCUMENT_PAGE;
				if (own) {
					// The document sheet reads its own cells without a name before them.
					const inside = path === documentPath && !ref.sheet && ref.page === undefined;
					if (ref.sheet !== 'doc' && !inside) continue;
				} else if (ref.sheet === 'doc') continue;
				const target = own
					? DOCUMENT_PAGE
					: ref.page === undefined
						? local
						: resolveVisioPage(context, ref.page);
				if (target !== undefined && target !== pageId) continue;
				// A named value of a page or of the drawing is recalculated with the shapes.
				const named =
					(path === pagesPart || path === documentPath) &&
					(ref.sheet === undefined || ref.sheet === (own ? 'doc' : 'page')) &&
					isRecalculatedSheetCell(node, root);
				if (target && named) {
					read.add(ref.cell.toLowerCase());
					continue;
				}
				if (
					!target ||
					!local ||
					!paths.has(path) ||
					node.localName !== 'Cell' ||
					node.namespaceURI !== root.namespaceURI ||
					ref.sheet !== (own ? 'doc' : 'page')
				)
					fail(
						'EDIT_UNSUPPORTED_PAGE_SIZE_DEPENDENCY',
						'The page setting is used outside a resolvable page formula.',
					);
				read.add(ref.cell.toLowerCase());
			}
		}
	}
	return read;
}

/** Inspect before the edit. The returned step reads the new values from the
 * transaction's pages part and only commits pages with changed formula caches.
 * `fixed` names cells whose readers cannot be refreshed: a formula that reads one is refused. */
export async function preparePageCellChange(
	pkg: VisioPackage,
	pagesPart: string,
	pages: Element,
	pagePaths: ReadonlyMap<string, string>,
	dirty: Map<string, Element>,
	pageId: string,
	changed: readonly string[],
	check: () => void,
	fixed: readonly string[] = [],
): Promise<() => void> {
	if (!changed.length && !fixed.length) return () => {};
	const roots = await editableVisioPageRoots(pkg, pagesPart, pages, pagePaths, dirty, check);
	// Include unknown Visio XML metadata, not just canonical sheets and inherited definitions.
	for (const path of pkg.paths())
		if (/^visio\/.*\.xml$/i.test(path) && !roots.has(path)) {
			check();
			roots.set(path, dirty.get(path) ?? (await pkg.readXml(path)));
		}
	const documentPath = (await related(pkg, '', 'document'))!;
	// The caller writes into its own tree of the drawing, not into a copy.
	if (pageId === DOCUMENT_PAGE) roots.set(documentPath, dirty.get(documentPath)!);
	const context = createVisioRecalculationContext(pages, roots.get(documentPath), {
		pagesPath: pagesPart,
		documentPath,
		maxCells: editMaxCells(pkg.maxXmlHeapBytes),
		memory: pkg.memory,
	});
	const names = [...changed, ...fixed];
	const page = children(pages, 'Page').find((node) => attribute(node, 'ID') === pageId);
	const sheet =
		pageId === DOCUMENT_PAGE
			? children(roots.get(documentPath), 'DocumentSheet')[0]
			: children(page, 'PageSheet')[0];
	const replaced = new Set(
		children(sheet, 'Cell').filter((node) => changed.includes(attribute(node, 'N') ?? '')),
	);
	const read = readPageCells(
		roots,
		pagesPart,
		context,
		pagePaths,
		pageId,
		documentPath,
		names,
		replaced,
		check,
	);
	if (fixed.some((name) => read.has(name.toLowerCase())))
		fail(
			'EDIT_UNSUPPORTED_DEPENDENCY',
			'A formula reads this cell of the page; it cannot be recalculated here.',
		);
	return () => {
		if (!read.size) return;
		const contents = new Map([...pagePaths].map(([id, path]) => [id, roots.get(path)!]));
		const cells = changed.map((cell) => ({ pageId, shapeId: '', cell }));
		const affected = recalculateVisioCells(contents, cells, {
			context,
			check,
			follow: false,
			storedValues: true,
			pageContext: pageFormulaContexts(pages),
		});
		for (const id of affected) dirty.set(pagePaths.get(id)!, contents.get(id)!);
		if (context.dirtySheets.has('document')) dirty.set(documentPath, roots.get(documentPath)!);
	};
}
