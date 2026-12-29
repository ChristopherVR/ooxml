/** Look up the cells a custom pattern uses, including those on another page of the same drawing. */
import { createVisioRecalculationContext, resolveVisioPage } from './edit-recalculate-context';
import type { VisioFormulaReference } from './formula';
import {
	attribute,
	child,
	children,
	readShapeElements,
	readSheet,
	type Cell,
	type RawShape,
	type Sheet,
} from './sheet';
import { visitShapeSheets, type ShapeContext } from './shapes';
import { visitSheetCells } from './sheet-lookup';
import type { PatternedPage } from './custom-patterns';

/** How many effective sheets to read on a page, including the members of master instances. */
const MAX_SHEETS = 5000;

/** The sheet a formula is in. */
interface Place {
	sheet: Sheet;
	/** What the page saves of it; a cell that is not in here has the formula of the master. */
	own: Sheet | undefined;
	/** The shapes of the instance it belongs to, by their IDs in the master. */
	instance?: ReadonlyMap<string, string> | undefined;
	cells?: Map<string, Source>;
}
interface Source {
	cell: Cell;
	/** `Sheet.n` in its formula is a shape of the master. */
	inMaster: boolean;
}
export interface Found extends Source {
	place: Place;
	/** Local references in the next formula resolve on the page we just followed. */
	pageId: string;
}
export class TooManySheets extends Error {}

function cellsOf(place: Place): Map<string, Source> {
	if (place.cells) return place.cells;
	const found = (place.cells = new Map<string, Source>());
	visitSheetCells(place.sheet, place.own, (cells, own, names) => {
		for (const [key, cell] of cells) {
			const local = own?.get(key);
			const inMaster = !!place.instance && (!local || local.formula === 'Inh');
			for (const name of names(key)) found.set(name.toLowerCase(), { cell, inMaster });
		}
	});
	return found;
}

function lookup(place: Place | undefined, pageId: string, name: string): Found | undefined {
	if (!place) return undefined;
	const source = cellsOf(place).get(name.toLowerCase());
	return source && { ...source, place, pageId };
}

/** The shapes of an instance by their IDs in its master, the shape of the master itself included. */
function instanceShapes(root: RawShape, master: readonly RawShape[]): Map<string, string> {
	const ids = new Map<string, string>();
	if (master.length === 1) ids.set(master[0]!.id, root.id);
	const pending = [...root.children];
	while (pending.length) {
		const { id, attributes, children } = pending.pop()!;
		const inMaster = id.includes(':master:') ? id.split(':').pop() : attributes.get('MasterShape');
		if (inMaster !== undefined && !ids.has(inMaster)) ids.set(inMaster, id);
		pending.push(...children);
	}
	return ids;
}

/** Reads the sheets of a page's shapes when they are asked for, with all of the same outermost shape. */
function sheetReader(contents: Element, context: ShapeContext) {
	// Keep pointers into the existing XML. Most shapes on a page will never be asked for.
	const roots = new Map<string, Element>();
	for (const root of children(child(contents, 'Shapes'), 'Shape'))
		for (const pending = [root]; pending.length;) {
			context.checkTime();
			const shape = pending.pop()!;
			const id = attribute(shape, 'ID');
			if (id && !roots.has(id)) roots.set(id, root);
			for (const member of children(child(shape, 'Shapes'), 'Shape')) pending.push(member);
		}
	const places = new Map<string, Place>();
	const done = new Set<Element>();
	const reading: ShapeContext = {
		...context,
		consumeExpansion: () => {
			if (places.size >= MAX_SHEETS) throw new TooManySheets();
		},
	};
	return (id: string): Place | undefined => {
		// A member only the master has is `instance:master:member`.
		const root = roots.get(id.split(':master:')[0]!);
		if (root && !done.has(root)) {
			if (places.size >= MAX_SHEETS) return undefined;
			done.add(root);
			const raw = readShapeElements([root]);
			const written = new Map<string, RawShape>();
			for (const pending = [...raw]; pending.length;) {
				const shape = pending.pop()!;
				written.set(shape.id, shape);
				if (written.size + places.size > MAX_SHEETS) return undefined;
				for (const member of shape.children) pending.push(member);
			}
			const instances = new Map<string, ReadonlyMap<string, string>>();
			visitShapeSheets(raw, reading, (shape, sheet, original) => {
				if (places.size >= MAX_SHEETS) throw new TooManySheets();
				const master = original.attributes.get('Master');
				if (master !== undefined) {
					const ids = instanceShapes(shape, context.masters.get(master) ?? []);
					for (const member of ids.values()) instances.set(member, ids);
				}
				places.set(shape.id, {
					sheet,
					own: written.get(shape.id),
					instance: instances.get(shape.id),
				});
			});
		}
		return places.get(id);
	};
}

/** Read sheets only on a request for a formula that needs them. The XML is already in the package cache. */
export function patternSheets(
	pageList: Element,
	contents: ReadonlyMap<string, Element>,
	documentRoot: Element,
	context: ShapeContext,
) {
	let pages: ReturnType<typeof createVisioRecalculationContext> | undefined;
	let document: Place | undefined;
	const pageSheets = new Map<string, Place>();
	const readers = new Map<string, ReturnType<typeof sheetReader>>();
	const other = (pageId: string, id: string) => {
		const root = contents.get(pageId);
		if (!root) return undefined;
		let read = readers.get(pageId);
		if (!read) {
			context.checkTime();
			read = sheetReader(root, context);
			readers.set(pageId, read);
		}
		return read(id);
	};
	const page = (id: string) => {
		let place = pageSheets.get(id);
		if (!place) {
			pages ??= createVisioRecalculationContext(pageList);
			const sheet = readSheet(pages.pageSheets.get(id));
			place = { sheet, own: sheet };
			pageSheets.set(id, place);
		}
		return place;
	};
	// Looking through a large group from elsewhere must not cost the page its own patterns.
	return (use: PatternedPage) => {
		const local = sheetReader(contents.get(use.page.id)!, context);
		const find = (reference: VisioFormulaReference, from: Found): Found | undefined => {
			const { shapeId, sheet, cell } = reference;
			let place: Place | undefined = from.place;
			let pageId = from.pageId;
			if (reference.page !== undefined) {
				pages ??= createVisioRecalculationContext(pageList);
				const target = resolveVisioPage(pages, reference.page);
				if (target === undefined) return undefined;
				if (target !== use.page.id) use.crossPage = true;
				pageId = target;
			}
			if (sheet === 'page') place = page(pageId);
			else if (sheet === 'doc') {
				if (!document) {
					const own = readSheet(child(documentRoot, 'DocumentSheet'));
					document = { sheet: own, own };
				}
				place = document;
			} else if (shapeId !== undefined) {
				// Only an unqualified Sheet.n in a master is relative to the instance.
				const id =
					from.inMaster && reference.page === undefined
						? from.place.instance!.get(shapeId)
						: shapeId;
				place =
					id === undefined ? undefined : pageId === use.page.id ? local(id) : other(pageId, id);
			}
			return lookup(place, pageId, cell);
		};
		const cellOf = (id: string, name: string) => lookup(local(id), use.page.id, name);
		return { find, cellOf };
	};
}
