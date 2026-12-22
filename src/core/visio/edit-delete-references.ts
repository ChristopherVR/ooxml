import { executableCellFormula, inertDoubleClickFormula } from './cell-formula';
import { topShape } from './edit-connector';
import { shapeIds } from './edit-instance-shape';
import { analyzeVisioFormula } from './formula';
import type { VisioPackage } from './package';
import { fail } from './package-common';
import { VISIO_LEGACY_NS, VISIO_NS, attribute } from './sheet';

const ID_ATTRIBUTES = ['FromSheet', 'ToSheet', 'ShapeID', 'SheetID'];
/** Check Diagram's issues go with their shape (edit.ts); masters number their shapes themselves. */
const OTHER_SCOPES = new Set(['Validation', 'MasterContents', 'Masters']);

/**
 * Refuses a deletion while a comment, a data row or a formula outside the page contents names one
 * of the shapes that go, members of groups and stencil shapes included: the next new shape may
 * take the freed ID and would inherit it. Retained cells of the page itself are checked by the
 * delete writer.
 */
export async function assertDeletedUnreferenced(
	pkg: VisioPackage,
	pagePaths: ReadonlySet<string>,
	roots: ReadonlyMap<string, Element>,
	targets: readonly { pageId: string; shapeId: string }[],
	check: () => void,
): Promise<void> {
	const removed = new Map<string, Set<string>>();
	for (const { pageId, shapeId } of targets) {
		const ids = removed.get(pageId) ?? new Set<string>();
		removed.set(pageId, ids);
		const root = roots.get(pageId);
		const shape = root && topShape(root, shapeId);
		for (const id of shape ? shapeIds(shape) : [shapeId]) ids.add(id);
	}
	const goes = (id: string | undefined, pageId: string | undefined): boolean =>
		id !== undefined &&
		(pageId === undefined
			? [...removed.values()].some((ids) => ids.has(id))
			: !!removed.get(pageId)?.has(id));

	const inspect = (node: Element, path: string, pageId: string | undefined): void => {
		// A comment or a data row names its page itself.
		const on = attribute(node, 'PageID') ?? pageId;
		if (ID_ATTRIBUTES.some((name) => goes(attribute(node, name), on)))
			fail('EDIT_REFERENCED_DELETE', 'Scoped metadata references the deleted shape.');
		const source = executableCellFormula(attribute(node, 'F'));
		if (!source || inertDoubleClickFormula(attribute(node, 'N') ?? '', source)) return;
		let analysis: ReturnType<typeof analyzeVisioFormula>;
		try {
			analysis = analyzeVisioFormula(source);
		} catch (error) {
			fail(
				'EDIT_UNSUPPORTED_PACKAGE_DEPENDENCY',
				`Cannot analyze formula in ${path}: ${error instanceof Error ? error.message : 'unsupported formula'}`,
			);
		}
		if (analysis.dynamic || analysis.references.some((ref) => goes(ref.shapeId, pageId)))
			fail(
				'EDIT_UNSUPPORTED_PACKAGE_DEPENDENCY',
				`Formula in ${path}, cell ${attribute(node, 'N') ?? node.localName} has affected or unknown dependencies outside editable page cells.`,
			);
	};

	for (const path of pkg.paths()) {
		if (!/^visio\/(?!masters\/).*\.xml$/i.test(path) || pagePaths.has(path)) continue;
		const root = await pkg.readXml(path);
		const known = (node: Element) =>
			node.namespaceURI === VISIO_NS || node.namespaceURI === VISIO_LEGACY_NS;
		if (known(root) && OTHER_SCOPES.has(root.localName)) continue;
		const pending: { node: Element; pageId: string | undefined }[] = [
			{ node: root, pageId: undefined },
		];
		while (pending.length) {
			check();
			const item = pending.pop()!;
			const { node } = item;
			let { pageId } = item;
			if (known(node)) {
				// A style names no shape of a page.
				if (node.localName === 'StyleSheets') continue;
				if (node.localName === 'Page' && root.localName === 'Pages') pageId = attribute(node, 'ID');
				inspect(node, path, pageId);
			}
			for (let child = node.firstChild; child; child = child.nextSibling)
				if (child.nodeType === 1) pending.push({ node: child as Element, pageId });
		}
	}
}
