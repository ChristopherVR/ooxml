import { executableCellFormula } from './cell-formula';
import { relationTerms } from './container-relationships';
import { canonicalCell, namesCell } from './edit-formatting-lookups';
import { effectiveFormula, instanceSheet, type InstanceSheet } from './edit-instance-sheet';
import type { MasterTemplate } from './edit-text-instance';
import { readsOne, unnamedReads } from './formula-unnamed-reads';
import { VisioPackageError } from './package-common';
import { attribute, children } from './sheet';

// Which shapes of a page may look a cell of another one up (`CONTAINERSHEETREF`, `LISTSHEETREF`).
// Most members of a container look nothing up, and one that cannot be merged with its master is no
// reason to refuse an edit: the saved relationships and the text of the formulas are asked first.

/** Whether a formula looks a sheet up through the containers and lists of the page. */
export const looksUp = (formula: string | undefined): formula is string =>
	!!formula && /\b(?:CONTAINER|LIST)SHEETREF\s*\(/i.test(formula);

/** Whether a formula may read one of `cells` (canonical names) on the sheet it looks up. */
export const mayName = (text: string, cells: ReadonlySet<string>): boolean =>
	namesCell(text, cells) || readsOne(unnamedReads(text)?.known, cells);

/** A formula on a top-level shape, written on the page or taken from its master. */
export interface PageLookup {
	readonly node: Element;
	readonly shape: Element;
	readonly text: string;
}

const relationsOf = (shape: Element): string | undefined =>
	attribute(
		children(shape, 'Cell').find((cell) => attribute(cell, 'N') === 'Relationships'),
		'F',
	);

/** The lookups written on a shape itself: a part of a stencil shape finds no container or list. */
const lookupsOf = (shape: Element): string[] =>
	[...children(shape, 'Cell'), ...children(shape, 'Section')]
		.flatMap((node) => [node, ...Array.from(node.getElementsByTagName('*'))])
		.map((node) => executableCellFormula(attribute(node, 'F')))
		.filter(looksUp);
const masterLookups = new WeakMap<Element, readonly string[]>();
function inheritedLookups(master: Element): readonly string[] {
	let result = masterLookups.get(master);
	if (!result) masterLookups.set(master, (result = lookupsOf(master)));
	return result;
}

/** The containers and lists of a page. `tops` holds its top-level shapes by ID. */
export function pageLookups(
	tops: ReadonlyMap<string, Element>,
	template: MasterTemplate,
	check: () => void,
) {
	// The shapes that belong to a container or list, as either side says.
	const inside = new Map<string, Set<string>>();
	const belongs = (member: string, owner: string) => {
		const members = inside.get(owner);
		if (members) members.add(member);
		else inside.set(owner, new Set([member]));
	};
	for (const [id, top] of tops) {
		check();
		const formula = relationsOf(top);
		if (!formula) continue;
		const terms = relationTerms(formula);
		for (const { kind, ids } of terms ?? [])
			for (const other of ids) {
				if (kind === 1 || kind === 2) belongs(other, id);
				if (kind === 4 || kind === 5) belongs(id, other);
			}
		// What a cell with more in it says is not known, so it counts both ways.
		if (!terms)
			for (const [, other] of formula.matchAll(/\bSheet\.(\d+)!/gi)) {
				belongs(other!, id);
				belongs(id, other!);
			}
	}
	/** Every shape inside one of `ids`, at any depth. */
	const membersOf = (ids: Iterable<string>): ReadonlySet<string> => {
		const found = new Set<string>();
		const pending = [...ids];
		for (const id of pending)
			for (const member of inside.get(id) ?? []) {
				check();
				if (found.has(member) || !tops.has(member)) continue;
				found.add(member);
				pending.push(member);
			}
		return found;
	};
	const masters = new Map<string, Promise<Element | undefined>>();
	const masterOf = (top: Element): Promise<Element | undefined> => {
		const id = attribute(top, 'Master');
		if (id === undefined) return Promise.resolve(undefined);
		let master = masters.get(id);
		if (!master) {
			// Nothing is inherited from a master that is missing.
			master = template(id).catch((error: unknown) => {
				if (error instanceof VisioPackageError && error.code === 'UNSUPPORTED_TEXT_EDIT')
					return undefined;
				throw error;
			});
			masters.set(id, master);
		}
		return master;
	};
	const sheets = new Map<string, InstanceSheet>();
	/** The sheet of a top-level shape over its master, without its parts. */
	const load = async (id: string): Promise<InstanceSheet | undefined> => {
		const top = tops.get(id);
		if (!top || sheets.has(id)) return sheets.get(id);
		const base =
			(await masterOf(top)) ?? top.ownerDocument!.createElementNS(top.namespaceURI, 'Shape');
		const sheet = instanceSheet(top, base, { group: true, picture: true });
		sheets.set(id, sheet);
		return sheet;
	};
	return {
		membersOf,
		sheet: (id: string): InstanceSheet | undefined => sheets.get(id),
		/** Loads what the lookups of a shape are answered from: a lane, its list, the chart. */
		async relate(id: string): Promise<void> {
			let next = [id];
			for (let step = 0; step < 3; step++) {
				const ids: string[] = [];
				for (const each of next) {
					const cell = (await load(each))?.byName.get('relationships');
					for (const term of relationTerms(cell && effectiveFormula(cell)) ?? [])
						if (term.kind === 4 || term.kind === 5) ids.push(...term.ids);
				}
				next = ids;
			}
		},
		/** The lookups that `members` take from their masters and that name one of `cells`. */
		async inherited(
			members: Iterable<string>,
			cells: ReadonlySet<string>,
		): Promise<readonly PageLookup[]> {
			const found: PageLookup[] = [];
			for (const id of members) {
				check();
				const shape = tops.get(id)!;
				const master = await masterOf(shape);
				if (!master || !inheritedLookups(master).some((text) => mayName(text, cells))) continue;
				for (const cell of (await load(id))!.cells) {
					const own = attribute(cell.local, 'F');
					const text = effectiveFormula(cell);
					if ((cell.local && own !== 'Inh') || !looksUp(text) || !mayName(text, cells)) continue;
					found.push({ node: cell.local ?? shape, shape, text });
				}
			}
			return found;
		},
	};
}

/**
 * Whether a shape inside one of the `changed` shapes has a lookup that names a changed cell. `Sheet.N!`
 * formulas are found by `assertNoPageDependents`.
 */
export async function lookedUp(
	root: Element,
	changed: ReadonlyMap<string, ReadonlySet<string>>,
	template: MasterTemplate,
	check: () => void,
): Promise<boolean> {
	const tops = new Map(
		children(root, 'Shapes')
			.flatMap((container) => children(container, 'Shape'))
			.map((shape) => [attribute(shape, 'ID') ?? '', shape]),
	);
	const page = pageLookups(tops, template, check);
	const members = page.membersOf(changed.keys());
	if (!members.size) return false;
	const cells = new Set([...changed.values()].flatMap((names) => [...names].map(canonicalCell)));
	for (const id of members) {
		check();
		if (lookupsOf(tops.get(id)!).some((text) => mayName(text, cells))) return true;
	}
	return (await page.inherited(members, cells)).length > 0;
}
