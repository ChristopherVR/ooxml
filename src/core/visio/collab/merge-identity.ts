// Which pages, masters and shapes of a saved drawing are those of the file that was opened. A saved
// file only has numbers, and a number that was freed by deleting something can be given out again.
import { masterScope } from './baseline';
import { DrawingKeys } from './keys';
import { openOf, attrOf } from './scan';
import { type DrawingSnapshot, type ShapeSnapshot, snapshotDrawing } from './snapshot';

type MasterSnapshot = DrawingSnapshot['masters'][number];

const cellIn = (shape: ShapeSnapshot, name: string): string | undefined => {
	const cell = shape.pieces.find(({ path }) => path === `c/${name}`);
	return cell && attrOf(openOf(cell.text), 'V');
};
const attribute = (name: string) => (shape: ShapeSnapshot) => attrOf(shape.open, name);
/** What a shape keeps when it is moved. */
const TRAITS = [
	(shape: ShapeSnapshot) => attrOf(shape.open, 'NameU') ?? attrOf(shape.open, 'Name'),
	attribute('Master'),
	attribute('Type'),
	(shape: ShapeSnapshot) => String(cellIn(shape, 'BeginX') !== undefined),
];

/** Whether `after` is another shape than `before`, whose number it has. */
function isOther(before: ShapeSnapshot, after: ShapeSnapshot): boolean {
	const [a, b] = [before, after].map(attribute('UniqueID'));
	if (a !== undefined && b !== undefined) return a !== b;
	const isMoved = ['PinX', 'PinY'].some((name) => cellIn(before, name) !== cellIn(after, name));
	return TRAITS.filter((trait) => trait(before) !== trait(after)).length > (isMoved ? 0 : 1);
}

/** Shapes whose number something else has now. Numbers are given out upwards from the highest. */
function otherShapes(before: readonly ShapeSnapshot[], after: readonly ShapeSnapshot[]): string[] {
	const now = new Map(after.map((shape) => [shape.id, shape]));
	const others: string[] = [];
	for (const shape of [...before].sort((a, b) => Number(b.id) - Number(a.id))) {
		const same = now.get(shape.id);
		if (!same) continue;
		if (!isOther(shape, same)) break;
		others.push(shape.key);
	}
	return others;
}

/** Nodes of the opened file whose number stands for something else in `after`. */
function replacedIn(opened: DrawingSnapshot, after: DrawingSnapshot): Set<string> {
	const gone = new Set<string>();
	const nameOf = (xml: string, name: string) => attrOf(openOf(xml), name);
	const pages = new Map(after.pages.map((page) => [page.id, page]));
	// A drawing keeps one page, and the number after the highest is the next to be given out.
	let isLast = opened.pages.length > 1;
	for (const page of [...opened.pages].sort((a, b) => Number(b.id) - Number(a.id))) {
		const now = pages.get(page.id);
		if (!now) continue;
		const others = otherShapes(page.shapes, now.shapes);
		const kept = page.shapes.filter(
			({ id, key }) => !others.includes(key) && now.shapes.some((shape) => shape.id === id),
		);
		const isRenamed = nameOf(page.xml, 'NameU') !== nameOf(now.xml, 'NameU');
		if (isLast && isRenamed && page.shapes.length && !kept.length) {
			gone.add(page.key);
			continue;
		}
		isLast = false;
		for (const key of others) gone.add(`${page.key}/${key}`);
	}
	const masters = new Map(after.masters.map((master) => [master.id, master]));
	for (const master of opened.masters) {
		const now = masters.get(master.id);
		if (!now) continue;
		const [a, b] = [master, now].map(({ xml }) => nameOf(xml, 'BaseID'));
		const isSame =
			a !== undefined && b !== undefined
				? a === b
				: ['NameU', 'UniqueID'].some((name) => nameOf(master.xml, name) === nameOf(now.xml, name));
		if (!isSame) gone.add(masterScope(master.key));
	}
	return gone;
}

/** Reads a version whose pages, masters and shapes keep the keys they have in the opened file. */
export async function snapshotBranch(
	bytes: Uint8Array,
	side: 'mine' | 'theirs',
	opened: DrawingSnapshot,
	other?: DrawingSnapshot,
): Promise<{ snapshot: DrawingSnapshot; keys: DrawingKeys }> {
	let gone: ReadonlySet<string> = new Set();
	const read = async (same: ReadonlyMap<string, MasterSnapshot>) => {
		const keys = new DrawingKeys(side);
		const pages = new Map(opened.pages.map(({ id, key }) => [id, key]));
		const masters = new Map(opened.masters.map(({ id, key }) => [id, key]));
		const shapes = new Map(
			[
				...opened.pages.map((page) => ({ scope: page.key, page })),
				...opened.masters.map((page) => ({ scope: masterScope(page.key), page })),
			].map(({ scope, page }) => [
				scope,
				new Map(
					page.shapes
						.filter(({ key }) => !gone.has(`${scope}/${key}`))
						.map(({ id, key }) => [id, key]),
				),
			]),
		);
		for (const { id, key } of opened.pages) if (gone.has(key)) pages.delete(id);
		for (const { id, key } of opened.masters) if (gone.has(masterScope(key))) masters.delete(id);
		for (const [id, master] of same) {
			masters.set(id, master.key);
			shapes.set(
				masterScope(master.key),
				new Map(master.shapes.map((shape) => [shape.id, shape.key])),
			);
		}
		keys.reset(pages, shapes, masters);
		return { snapshot: await snapshotDrawing(bytes, keys), keys };
	};
	let first = await read(new Map());
	gone = replacedIn(opened, first.snapshot);
	if (gone.size) first = await read(new Map());
	if (!other) return first;
	// A stencil shape that both dropped for the first time brings one master, not two.
	const known = new Set(
		opened.masters.filter(({ key }) => !gone.has(masterScope(key))).map(({ id }) => id),
	);
	const added = new Map(
		other.masters
			.filter(({ id }) => !known.has(id))
			.map((master) => [signatureOf(master), master] as const),
	);
	const same = new Map(
		first.snapshot.masters.flatMap((master) => {
			const twin = known.has(master.id) ? undefined : added.get(signatureOf(master));
			return twin ? [[master.id, twin] as const] : [];
		}),
	);
	return same.size ? read(same) : first;
}

/** What a master is, without its number, its icon and what is made up for each copy. */
function signatureOf(master: MasterSnapshot): string {
	const element = master.xml
		.replace(/\s(?:ID|UniqueID)\s*=\s*(?:"[^"]*"|'[^']*')/g, '')
		.replace(/<Icon\b[^>]*>[^<]*<\/Icon>/, '');
	return JSON.stringify([
		element,
		Array.from(master.part),
		master.shapes.map(({ id, open, pieces }) => [id, open, pieces.map(({ text }) => text)]),
		master.connects.map(({ entry: { fk: _from, tk: _to, ...rest } }) => rest),
	]);
}
