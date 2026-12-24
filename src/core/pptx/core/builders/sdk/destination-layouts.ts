/**
 * Use Destination Theme: the layouts of a deck that stand in for those of slides brought into it.
 */
import type JSZip from 'jszip';
import { buildXml, elements, parseXml, type XmlElement } from '../../../../xml/index';
import {
	parseRelationships,
	relationshipsPartFor,
	resolvePartPath,
} from '../../../../opc/relationships';

const PRESENTATION = 'ppt/presentation.xml';
const child = (parent: XmlElement | undefined, name: string) =>
	parent && elements(parent).find((node) => node.localName === name);

/** The internal parts `part` relates to with a relationship of `type`, in the order `list` has. */
async function related(zip: JSZip, part: string, type: string, list?: XmlElement) {
	const xml = await zip.file(relationshipsPartFor(part))?.async('string');
	const found = [...parseRelationships(xml ?? '').values()].filter(
		(entry) => entry.type.endsWith(`/${type}`) && entry.mode !== 'External',
	);
	const order = list
		? elements(list).map(
				(entry) => Array.from(entry.attributes).find(({ name }) => name.endsWith(':id'))?.value,
			)
		: [];
	const rank = (id: string) => (order.includes(id) ? order.indexOf(id) : order.length);
	return found
		.sort((a, b) => rank(a.id) - rank(b.id))
		.map(({ target }) => resolvePartPath(part, target))
		.filter((path) => zip.file(path));
}
async function rootOf(zip: JSZip, part: string): Promise<XmlElement | undefined> {
	const xml = await zip.file(part)?.async('string');
	return xml ? parseXml(xml).documentElement : undefined;
}

interface Layout {
	readonly path: string;
	readonly root: XmlElement;
}
const nameOf = ({ root }: Layout) =>
	child(root, 'cSld')?.getAttribute('name')?.trim().toLowerCase() ?? '';
const typeOf = ({ root }: Layout) => root.getAttribute('type') ?? '';

/** The layouts of the master the slide at `neighbour` uses, else of the first master. */
async function ownLayouts(zip: JSZip, neighbour: string | undefined): Promise<Layout[]> {
	const presentation = await rootOf(zip, PRESENTATION);
	const masters = await related(
		zip,
		PRESENTATION,
		'slideMaster',
		child(presentation, 'sldMasterIdLst'),
	);
	const [near] = neighbour ? await related(zip, neighbour, 'slideLayout') : [];
	const [home] = near ? await related(zip, near, 'slideMaster') : [];
	for (const master of home ? [home, ...masters] : masters) {
		const list = child(await rootOf(zip, master), 'sldLayoutIdLst');
		const layouts: Layout[] = [];
		for (const path of await related(zip, master, 'slideLayout', list)) {
			const root = await rootOf(zip, path);
			if (root) layouts.push({ path, root });
		}
		if (layouts.length) return layouts;
	}
	throw new Error('The presentation has no layout to use');
}

const placeholders = (root: XmlElement) =>
	Array.from(root.getElementsByTagNameNS('*', 'ph')).map((node) => {
		const idx = node.getAttribute('idx') || '0';
		return {
			node,
			// ph is in p:nvPr, in the non-visual properties of its object.
			shape: node.parentNode?.parentNode?.parentNode as XmlElement,
			type: node.getAttribute('type') ?? '',
			// PowerPoint's -1: a placeholder without a counterpart.
			idx: idx === '4294967295' ? '0' : idx,
		};
	});
type Placeholder = ReturnType<typeof placeholders>[number];

/** `ctrTitle` stands for `title`; the text and content kinds stand for each other. */
const kindOf = ({ type }: Placeholder) =>
	type === 'ctrTitle' ? 'title' : ['', 'obj', 'subTitle'].includes(type) ? 'body' : type;
const isHeaderFooter = ({ type }: Placeholder) => ['dt', 'ftr', 'hdr', 'sldNum'].includes(type);

/** Whether an object with the placeholder `wanted` takes its frame and style from `found`. */
const inherits = (wanted: Placeholder, found: Placeholder) =>
	isHeaderFooter(wanted) || isHeaderFooter(found)
		? wanted.type === found.type
		: wanted.idx === found.idx &&
			(wanted.type === found.type ||
				!found.type ||
				!wanted.type ||
				kindOf(wanted) === kindOf(found));

function frameOf({ shape }: Placeholder): XmlElement | undefined {
	const xfrm = child(child(shape, 'spPr'), 'xfrm') ?? child(shape, 'xfrm');
	return child(xfrm, 'ext') && xfrm;
}

/**
 * Fits the placeholders of a slide to its new layout. One without a counterpart there takes a free
 * placeholder of its kind. When there is none, the frame it had from its own layout or master is
 * written on the slide: without one the object would have no size.
 */
function fitPlaceholders(
	slide: XmlElement,
	ownLayout: XmlElement,
	ownMaster: XmlElement | undefined,
	layout: XmlElement,
): boolean {
	const wanted = placeholders(slide);
	const offered = placeholders(layout);
	const free = offered.filter((found) => !wanted.some((entry) => inherits(entry, found)));
	let changed = false;
	for (const entry of wanted) {
		if (offered.some((found) => inherits(entry, found))) continue;
		const slot = free.findIndex((found) => kindOf(found) === kindOf(entry));
		const properties = child(entry.shape, 'spPr');
		if (properties && !frameOf(entry) && slot < 0) {
			const above = [
				placeholders(ownLayout).find((found) => inherits(entry, found)),
				ownMaster && placeholders(ownMaster).find((found) => kindOf(found) === kindOf(entry)),
			];
			const frame = above.map((found) => found && frameOf(found)).find((found) => found);
			if (!frame) continue;
			properties.insertBefore(slide.ownerDocument!.importNode(frame, true), properties.firstChild);
			changed = true;
		} else if (slot >= 0) {
			const [found] = free.splice(slot, 1);
			for (const name of ['type', 'idx']) {
				const value = found!.node.getAttribute(name);
				if (value) entry.node.setAttribute(name, value);
				else entry.node.removeAttribute(name);
			}
			changed = true;
		}
	}
	return changed;
}

/**
 * For each layout the `slides` of `source` use, the layout of `zip` to use instead: the one of the
 * same name, else of the same type, else the first, of the master the slide `neighbour` has.
 *
 * `source` is a private copy: the placeholders of its slides are fitted to their new layout.
 */
export async function destinationLayouts(
	zip: JSZip,
	source: JSZip,
	slides: readonly string[],
	neighbour: string | undefined,
): Promise<Map<string, string>> {
	const own = await ownLayouts(zip, neighbour);
	const result = new Map<string, string>();
	for (const slide of slides) {
		const [path] = await related(source, slide, 'slideLayout');
		const root = path && (await rootOf(source, path));
		if (!path || !root) continue;
		const from: Layout = { path, root };
		const name = nameOf(from);
		const type = typeOf(from);
		const layout =
			(name && own.find((candidate) => nameOf(candidate) === name)) ||
			(type && own.find((candidate) => typeOf(candidate) === type)) ||
			own[0]!;
		result.set(path, layout.path);

		const [masterPath] = await related(source, path, 'slideMaster');
		const master = masterPath ? await rootOf(source, masterPath) : undefined;
		const slideRoot = await rootOf(source, slide);
		if (slideRoot && fitPlaceholders(slideRoot, root, master, layout.root))
			source.file(slide, buildXml(slideRoot.ownerDocument!));
	}
	return result;
}
