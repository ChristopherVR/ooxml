import {
	assertNoCrossPageReaders,
	assertNoPageDependents,
	storedSheetsOf,
} from './edit-instance-checks';
import { rowKey, sectionKey } from './edit-instance-sheet';
import { fail } from './package-common';
import { attribute, children } from './sheet';

const refuse = (message: string): never => fail('UNSUPPORTED_CHANGE_SHAPE', message);
const members = (shape: Element): Element[] =>
	children(shape, 'Shapes').flatMap((container) => children(container, 'Shape'));

/** The cells of one shape by where they are: `Width`, `User:0/ShapeType/Value`. */
function cellsOf(shape: Element): Map<string, Element> {
	const found = new Map<string, Element>();
	const add = (owner: Element, at: string) => {
		for (const cell of children(owner, 'Cell')) found.set(`${at}${attribute(cell, 'N')}`, cell);
	};
	add(shape, '');
	for (const section of children(shape, 'Section')) {
		const at = `${sectionKey(section)}/`;
		add(section, at);
		for (const row of children(section, 'Row')) add(row, `${at}${rowKey(row)}/`);
	}
	return found;
}

/** The type of an org chart position, which the masters differ in. */
const TYPE_CELL = 'User:0/ShapeType/Value';
const formula = (cell: Element) => attribute(cell, 'F') ?? '';
function sameValue(a: Element, b: Element): boolean {
	const [x, y] = [attribute(a, 'V') ?? '', attribute(b, 'V') ?? ''];
	return x === y || (x !== '' && y !== '' && Math.abs(Number(x) - Number(y)) <= 1e-9);
}
const replaceClass = (template: Element) => {
	const cell = cellsOf(template).get('User:0/msvReplaceClass/Value');
	return cell && attribute(cell, 'V');
};

interface Part {
	/** The shape on the page. */
	shape: Element;
	from: Element;
	to: Element;
}

/**
 * The parts of a group instance beside those of its master and of the new one, which must be made
 * of the same shapes. A shape with a master of its own (a data graphic's callout) or with none
 * was added on the page: it stays as it is.
 */
function pairParts(instance: Element, from: Element, to: Element, check: () => void): Part[] {
	const parts: Part[] = [{ shape: instance, from, to }];
	for (const part of parts) {
		check();
		const named = (template: Element) =>
			new Map(members(template).map((shape) => [attribute(shape, 'ID') ?? '', shape]));
		const [before, after] = [named(part.from), named(part.to)];
		const same =
			before.size === after.size &&
			[...before].every(([id, shape]) => {
				const other = after.get(id);
				return other && attribute(other, 'Type') === attribute(shape, 'Type');
			});
		if (!same) refuse('The new master is made of other parts than this stencil shape.');
		for (const shape of members(part.shape)) {
			const id = attribute(shape, 'MasterShape');
			if (id === undefined || shape.hasAttribute('Master')) continue;
			const [old, next] = [before.get(id), after.get(id)];
			if (!old || !next) return refuse('A part of this stencil shape is not in its master.');
			parts.push({ shape, from: old, to: next });
		}
	}
	return parts;
}

/**
 * A group instance becomes an instance of another master made of the same parts, as the four
 * position types of Visio's org chart stencil are: they differ in `User.ShapeType` and what
 * follows from it, and the masters' own Change Position Type menu only sets that cell. So all the
 * shape holds itself stays: size, text, formatting, Shape Data, links, pictures and glue. Only
 * the caches of cells the two masters give another value are dropped, for the new master's.
 */
export function switchGroupMaster(
	roots: ReadonlyMap<string, Element>,
	pageId: string,
	instance: Element,
	from: Element,
	to: Element,
	check: () => void,
): void {
	const kind = replaceClass(from);
	if (!kind || kind !== replaceClass(to))
		refuse('A stencil group can only take a master of its own kind, as another position type is.');
	const parts = pairParts(instance, from, to, check);
	// The type may have been set on the page, by Visio's own menu; what follows it then differs
	// from the old master as well.
	const type = cellsOf(instance).get(TYPE_CELL);
	const typed = !!type && attribute(type, 'F') !== 'Inh';
	const stale: Element[] = typed ? [type] : [];
	const changed = new Map<string, Set<string>>();
	for (const part of parts) {
		check();
		const [before, after, own] = [cellsOf(part.from), cellsOf(part.to), cellsOf(part.shape)];
		const names = new Set<string>();
		for (const path of new Set([...before.keys(), ...after.keys()])) {
			const [old, next, cell] = [before.get(path), after.get(path), own.get(path)];
			if (old && next && formula(old) === formula(next) && sameValue(old, next)) continue;
			const [section, row, name] = path.split('/');
			names.add((row === undefined ? path : `${section!.split(':')[0]}.${row}`).toLowerCase());
			if (name !== undefined) names.add(`${section!.split(':')[0]}.${row}.${name}`.toLowerCase());
			if (!cell || attribute(cell, 'F') !== 'Inh') continue;
			if (typed || !old || sameValue(cell, old)) stale.push(cell);
			else if (!next || formula(old) !== formula(next))
				refuse(
					`The new master works out ${path.split('/').at(-1)} in another way than this shape.`,
				);
		}
		if (names.size) changed.set(attribute(part.shape, 'ID') ?? '', names);
	}
	assertNoPageDependents(
		roots.get(pageId)!,
		instance,
		changed,
		check,
		storedSheetsOf(roots, pageId),
	);
	assertNoCrossPageReaders(roots, pageId, changed, check);
	for (const cell of stale) {
		let owner = cell.parentElement!;
		owner.removeChild(cell);
		// A row or section that only held the cache goes with it.
		while (
			/^(?:Row|Section)$/.test(owner.localName) &&
			!owner.hasAttribute('Del') &&
			!children(owner, 'Cell').length &&
			!children(owner, 'Row').length
		) {
			const parent = owner.parentElement!;
			parent.removeChild(owner);
			owner = parent;
		}
	}
}
