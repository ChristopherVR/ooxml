import { masterRoot } from './edit-master-index';
import type { VisioPackage } from './package';
import { indexedPart, related, visioXml } from './parts';
import { attribute, children } from './sheet';

/** Finds the shape an instance inherits from: the top-level shape of its master. */
export type GraphicMasters = (masterId: string | undefined) => Promise<Element | undefined>;

async function masterEntries(pkg: VisioPackage): Promise<{ part: string; entries: Element[] }> {
	const document = (await related(pkg, '', 'document'))!;
	const part = await related(pkg, document, 'masters', false);
	const entries = part ? children(await visioXml(pkg, part, 'Masters'), 'Master') : [];
	return { part: part ?? '', entries };
}

/** The masters a drawing has: their IDs by their UniqueID in upper case. */
export async function masterIdentities(pkg: VisioPackage): Promise<Map<string, string>> {
	const found = new Map<string, string>();
	for (const entry of (await masterEntries(pkg)).entries) {
		const unique = attribute(entry, 'UniqueID')?.toUpperCase();
		if (unique && !found.has(unique)) found.set(unique, attribute(entry, 'ID') ?? '');
	}
	return found;
}

/** Read the masters of a drawing as they are asked for, each once. */
export function graphicMasters(pkg: VisioPackage): GraphicMasters {
	let entries: Promise<{ part: string; masters: Map<string, Element> }> | undefined;
	const roots = new Map<string, Promise<Element | undefined>>();
	const load = async () => {
		const { part, entries: all } = await masterEntries(pkg);
		return { part, masters: new Map(all.map((entry) => [attribute(entry, 'ID') ?? '', entry])) };
	};
	const read = async (id: string): Promise<Element | undefined> => {
		const { part, masters } = await (entries ??= load());
		const entry = masters.get(id);
		if (!entry) return undefined;
		const contents = await indexedPart(pkg, part, entry, 'master');
		return masterRoot(await visioXml(pkg, contents, 'MasterContents'));
	};
	return async (id) => {
		if (id === undefined) return undefined;
		let root = roots.get(id);
		if (!root) roots.set(id, (root = read(id)));
		return root;
	};
}

const removed = (node: Element) => ['1', 'true'].includes(attribute(node, 'Del') ?? '');

/** The rows of a section by name: the shape's own cells over those of its master. */
function rowsNamed(sheet: Element | undefined, section: string, name: string): Element[] {
	return children(sheet, 'Section')
		.filter((item) => attribute(item, 'N') === section)
		.flatMap((item) => children(item, 'Row'))
		.filter((row) => attribute(row, 'N') === name);
}

/** The cells of a named row in effect, or nothing when the shape has no such row. */
export function graphicRow(
	own: Element,
	master: Element | undefined,
	section: string,
	name: string,
): Map<string, Element> | undefined {
	const local = rowsNamed(own, section, name);
	if (local.some(removed)) return undefined;
	const all = [...rowsNamed(master, section, name).filter((row) => !removed(row)), ...local];
	if (!all.length) return undefined;
	const found = new Map<string, Element>();
	for (const row of all)
		for (const node of children(row, 'Cell')) found.set(attribute(node, 'N') ?? '', node);
	return found;
}

/** The value in effect of a named row's `Value` cell. */
export const graphicRowValue = (
	own: Element,
	master: Element | undefined,
	section: string,
	name: string,
): string | undefined => {
	const value = graphicRow(own, master, section, name)?.get('Value');
	return value && attribute(value, 'V');
};

/** A cell in effect: the shape's own, else its master's. */
export const graphicCell = (
	own: Element | undefined,
	master: Element | undefined,
	name: string,
): Element | undefined => {
	const named = (sheet: Element | undefined) =>
		children(sheet, 'Cell').find((node) => attribute(node, 'N') === name);
	const local = named(own);
	return local?.hasAttribute('V') ? local : (named(master) ?? local);
};
