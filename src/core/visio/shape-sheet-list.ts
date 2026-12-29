import { VisioPackage } from './package';
import { fail } from './package-common';
import { indexedPart, related, visioXml } from './parts';
import { attribute, children } from './sheet';

/** A style sheet, or a shape or page of a master, whose ShapeSheet can be shown. */
export interface VisioStoredSheet {
	id: string;
	name: string;
}
export interface VisioMasterSheets extends VisioStoredSheet {
	/** Every shape of the master, those inside groups too, in document order. */
	shapes: VisioStoredSheet[];
}
export interface VisioStoredSheets {
	styles: VisioStoredSheet[];
	masters: VisioMasterSheets[];
	/** The drawing has more than are listed. */
	more: boolean;
}

const MAX_SHEETS = 2000;

const named = (node: Element, fallback: string): VisioStoredSheet => {
	const id = attribute(node, 'ID') ?? '';
	const name = attribute(node, 'NameU') ?? attribute(node, 'Name') ?? `${fallback}.${id}`;
	return { id, name: name.slice(0, 256) };
};

const styleSheets = (document: Element) =>
	children(children(document, 'StyleSheets')[0], 'StyleSheet');

function* shapesIn(root: Element): Generator<Element> {
	const pending = [root];
	for (let node = pending.pop(); node; node = pending.pop()) {
		if (node !== root) yield node;
		pending.push(...children(children(node, 'Shapes')[0], 'Shape').reverse());
	}
}

async function documentRoot(pkg: VisioPackage) {
	const path = (await related(pkg, '', 'document'))!;
	return { path, root: await visioXml(pkg, path, 'VisioDocument') };
}

async function mastersOf(pkg: VisioPackage, documentPath: string) {
	const path = await related(pkg, documentPath, 'masters', false);
	const nodes = path ? children(await visioXml(pkg, path, 'Masters'), 'Master') : [];
	const contents = async (master: Element) =>
		visioXml(pkg, await indexedPart(pkg, path!, master, 'master'), 'MasterContents');
	return { nodes, contents };
}

/** The style sheets and masters of a drawing, for a list to choose a ShapeSheet from. */
export async function listVisioStoredSheets(
	input: Uint8Array | ArrayBuffer,
): Promise<VisioStoredSheets> {
	const pkg = await VisioPackage.openReadOnly(input);
	const { path, root } = await documentRoot(pkg);
	let room = MAX_SHEETS;
	const all = styleSheets(root);
	const styles = all.slice(0, room).map((node) => named(node, 'Style'));
	room -= styles.length;
	let more = styles.length < all.length;
	const masters: VisioMasterSheets[] = [];
	const { nodes, contents } = await mastersOf(pkg, path);
	for (const master of nodes) {
		if (--room < 0) {
			more = true;
			break;
		}
		const shapes: VisioStoredSheet[] = [];
		for (const shape of shapesIn(await contents(master))) {
			if (--room < 0) {
				more = true;
				break;
			}
			shapes.push(named(shape, 'Sheet'));
		}
		masters.push({ ...named(master, 'Master'), shapes });
	}
	return { styles, masters, more };
}

/** The element of a style sheet, of a master's page or of a shape in it. */
export async function storedSheetElement(
	pkg: VisioPackage,
	target: { styleId: string } | { masterId: string; shapeId?: string },
): Promise<Element | undefined> {
	const missing = () => fail('EDIT_TARGET_NOT_FOUND', 'The drawing has no such ShapeSheet.');
	const { path, root } = await documentRoot(pkg);
	const find = (nodes: Iterable<Element>, id: string): Element => {
		for (const node of nodes) if (attribute(node, 'ID') === id) return node;
		return missing();
	};
	if ('styleId' in target) return find(styleSheets(root), target.styleId);
	const { nodes, contents } = await mastersOf(pkg, path);
	const master = find(nodes, target.masterId);
	return target.shapeId === undefined
		? children(master, 'PageSheet')[0]
		: find(shapesIn(await contents(master)), target.shapeId);
}
