// Which pages, masters and shapes of a saved drawing are those of the file that was opened. A saved
// file only has numbers, and a number that was freed by deleting something can be given out again.
import { masterScope } from './baseline';
import { type DrawingLink, follow } from './drawing-link';
import { DrawingKeys } from './keys';
import { eachRef } from './merge-links';
import { openOf, attrOf } from './scan';
import { type DrawingSnapshot, type ShapeSnapshot, snapshotDrawing } from './snapshot';

type MasterSnapshot = DrawingSnapshot['masters'][number];
type PageSnapshot = DrawingSnapshot['pages'][number];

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

const nameOf = (xml: string, name: string) => attrOf(openOf(xml), name);
const universalName = (page: { xml: string }) =>
	nameOf(page.xml, 'NameU') ?? nameOf(page.xml, 'Name');
/** A name that a person gave. Visio and this editor never change such a universal name again. */
const isNamed = (page: PageSnapshot) =>
	['1', 'true'].includes(nameOf(page.xml, 'IsCustomNameU') ?? '');
/** The name that Visio gives to a new page, and never to one that is there. */
const AUTOMATIC = /^Page-\d+$/;
const markup = (shape: ShapeSnapshot) =>
	JSON.stringify([shape.open, shape.pieces.map(({ text }) => text)]);

/**
 * Whether the page that has the number of `before` now is another one. `maybe` when a page that was
 * empty and had an automatic name got a first name and shapes: it was renamed and drawn on, or
 * deleted and its number given to a new page.
 */
function isOtherPage(
	before: PageSnapshot,
	after: PageSnapshot,
	kept: readonly ShapeSnapshot[],
): boolean | 'maybe' {
	const name = universalName(after) ?? '';
	if (universalName(before) === name) return false;
	const now = new Map(after.shapes.map((shape) => [shape.id, shape]));
	if (kept.some((shape) => markup(shape) === markup(now.get(shape.id)!))) return false;
	if (isNamed(before) || (!isNamed(after) && AUTOMATIC.test(name))) return true;
	if (before.shapes.length) return !kept.length;
	return after.shapes.length ? 'maybe' : false;
}

/** Whether the master that has the number of `before` now is another one. */
function isOtherMaster(before: MasterSnapshot, after: MasterSnapshot): boolean {
	const both = (name: string) => [before, after].map(({ xml }) => nameOf(xml, name));
	const [base, baseNow] = both('BaseID');
	if (base !== undefined && baseNow !== undefined) return base !== baseNow;
	const [name, nameNow] = both('NameU');
	const [unique, uniqueNow] = both('UniqueID');
	if (name === nameNow) return false;
	if (unique !== undefined || uniqueNow !== undefined) return unique !== uniqueNow;
	// Only the name tells: a renamed master still has something of what it was.
	const now = new Map(after.shapes.map((shape) => [shape.id, shape]));
	return (
		before.shapes.length > 0 &&
		!before.shapes.some((shape) => {
			const same = now.get(shape.id);
			return same && markup(shape) === markup(same);
		})
	);
}

interface Replaced {
	/** Nodes of the opened file whose number stands for something else. */
	gone: Set<string>;
	/** Those that may as well have been renamed, with the new name. */
	unsure: Map<string, string>;
}
/** With `isStep` the pages are known to be the same, but not their shapes. */
function replacedIn(opened: DrawingSnapshot, after: DrawingSnapshot, isStep: boolean): Replaced {
	const gone = new Set<string>();
	const unsure = new Map<string, string>();
	const pages = new Map(after.pages.map((page) => [page.id, page]));
	// A drawing keeps one page, and the number after the highest is the next to be given out.
	let isLast = !isStep && opened.pages.length > 1;
	for (const page of [...opened.pages].sort((a, b) => Number(b.id) - Number(a.id))) {
		const now = pages.get(page.id);
		if (!now) continue;
		const others = new Set(otherShapes(page.shapes, now.shapes));
		const ids = new Set(now.shapes.map(({ id }) => id));
		const kept = page.shapes.filter(({ id, key }) => !others.has(key) && ids.has(id));
		const isOther = isLast && isOtherPage(page, now, kept);
		if (isOther) {
			gone.add(page.key);
			if (isOther === 'maybe') unsure.set(page.key, universalName(now) ?? '');
			continue;
		}
		isLast = false;
		for (const key of others) gone.add(`${page.key}/${key}`);
	}
	const masters = new Map(after.masters.map((master) => [master.id, master]));
	for (const master of opened.masters) {
		const now = masters.get(master.id);
		if (now && isOtherMaster(master, now)) gone.add(masterScope(master.key));
	}
	return { gone, unsure };
}

type Masters = ReadonlyMap<string, MasterSnapshot>;
export interface Branch {
	snapshot: DrawingSnapshot;
	keys: DrawingKeys;
}
interface Numbers {
	pages: Map<string, string>;
	masters: Map<string, string>;
	shapes: Map<string, Map<string, string>>;
}

/** The keys of the opened file by the numbers that `link` says its things have in a version. */
function numbersBy(link: DrawingLink | undefined, opened: DrawingSnapshot): Numbers {
	const numbers: Numbers = { pages: new Map(), masters: new Map(), shapes: new Map() };
	eachRef(opened, (node, ref) => {
		const now = follow(link, ref)?.split('/');
		if (!now) return;
		const [kind, id, shape] = now;
		if (shape === undefined) {
			const isPage = kind === 'p';
			(isPage ? numbers.pages : numbers.masters).set(id!, isPage ? node : node.slice(2));
			numbers.shapes.set(node, new Map());
			return;
		}
		const slash = node.lastIndexOf('/');
		numbers.shapes.get(node.slice(0, slash))?.set(shape, node.slice(slash + 1));
	});
	return numbers;
}

/** The keys of the opened file by number, without what `gone` lists. */
function numbersWithout(gone: ReadonlySet<string>, opened: DrawingSnapshot): Numbers {
	const numbers = numbersBy(undefined, opened);
	for (const [scope, shapes] of numbers.shapes)
		for (const [id, key] of shapes) if (gone.has(`${scope}/${key}`)) shapes.delete(id);
	for (const [id, key] of numbers.pages) if (gone.has(key)) numbers.pages.delete(id);
	for (const [id, key] of numbers.masters)
		if (gone.has(masterScope(key))) numbers.masters.delete(id);
	return numbers;
}

/** What is known about where the things of the opened file are in a version. */
export type KnownLink = DrawingLink | 'same' | 'step';

/** Reads one version whose pages, masters and shapes keep the keys they have in the opened file. */
class BranchReader {
	#gone: ReadonlySet<string> = new Set();
	constructor(
		readonly bytes: Uint8Array,
		readonly side: 'mine' | 'theirs',
		readonly opened: DrawingSnapshot,
		/**
		 * With a link it is known what became of everything. A `step` is a version that one edit made:
		 * its pages are those with their numbers, whatever they are called. Otherwise the numbers and
		 * what things look like have to tell.
		 */
		readonly link: KnownLink | undefined,
	) {}

	/** Everything has the keys of the opened file but what `gone` lists; `same` has other ones. */
	async read(gone?: ReadonlySet<string>, same: Masters = new Map()): Promise<Branch> {
		const { link, opened } = this;
		if (gone) this.#gone = gone;
		const keys = new DrawingKeys(this.side);
		const isLinked = link !== undefined && link !== 'step';
		const { pages, masters, shapes } = isLinked
			? numbersBy(link === 'same' ? undefined : link, opened)
			: numbersWithout(this.#gone, opened);
		for (const [id, master] of same) {
			masters.set(id, master.key);
			shapes.set(
				masterScope(master.key),
				new Map(master.shapes.map((shape) => [shape.id, shape.key])),
			);
		}
		keys.reset(pages, shapes, masters);
		return { snapshot: await snapshotDrawing(this.bytes, keys), keys };
	}

	/** What `branch`, read by number, has something else for. */
	replaced({ snapshot }: Branch): Replaced {
		const { link, opened } = this;
		if (link === undefined || link === 'step') return replacedIn(opened, snapshot, !!link);
		const names = snapshot.pages.map((page) => [page.key, universalName(page) ?? ''] as const);
		return { gone: new Set(), unsure: new Map(names) };
	}
}

/** Reads a later version of the opened file alone. A page that may have been renamed was. */
export async function snapshotBranch(
	bytes: Uint8Array,
	opened: DrawingSnapshot,
	link?: KnownLink,
): Promise<Branch> {
	const reader = new BranchReader(bytes, 'theirs', opened, link);
	const first = await reader.read();
	const { gone, unsure } = reader.replaced(first);
	for (const key of unsure.keys()) gone.delete(key);
	return gone.size ? reader.read(gone) : first;
}

/** Reads both versions with the keys of the opened file, and one key for what both added alike. */
export async function snapshotBranches(
	opened: DrawingSnapshot,
	local: Uint8Array,
	remote: Uint8Array,
	links: { mine?: KnownLink | undefined; theirs?: KnownLink | undefined } = {},
): Promise<{ mine: Branch; theirs: Branch }> {
	const ownReader = new BranchReader(local, 'mine', opened, links.mine);
	const otherReader = new BranchReader(remote, 'theirs', opened, links.theirs);
	let mine = await ownReader.read();
	let theirs = await otherReader.read();
	const own = ownReader.replaced(mine);
	const other = otherReader.replaced(theirs);
	// Where it matters whether a page was renamed or replaced, that is because both drew on it: then
	// it counts as another page, and the merge asks. One new name in both is a name of the old page.
	const isDrawn = ({ snapshot }: Branch, key: string) =>
		snapshot.pages.some((page) => page.key === key && page.shapes.length);
	for (const [found, away, there] of [
		[own, theirs, other],
		[other, mine, own],
	] as const)
		for (const [key, name] of found.unsure)
			if (!isDrawn(away, key) || name === there.unsure.get(key)) found.gone.delete(key);
	if (own.gone.size) mine = await ownReader.read(own.gone);
	if (other.gone.size) theirs = await otherReader.read(other.gone);

	// A stencil shape that both dropped for the first time brings one master, not two.
	const known = new Set(opened.masters.map(({ key }) => key));
	const added = ({ snapshot }: Branch) => snapshot.masters.filter(({ key }) => !known.has(key));
	const stored = new Map(added(theirs).map((master) => [signatureOf(master), master] as const));
	const same = new Map(
		added(mine).flatMap((master) => {
			const twin = stored.get(signatureOf(master));
			return twin ? [[master.id, twin] as const] : [];
		}),
	);
	if (same.size) mine = await ownReader.read(undefined, same);
	return { mine, theirs };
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
