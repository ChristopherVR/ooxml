import { relationshipsPartFor, resolvePartPath } from '../opc/relationships';
import { NS, parseXml } from '../xml/index';
import { calloutInstanceMarkup } from './data-graphic-instance';
import { calloutDefinition, importMarkup } from './data-graphic-masters';
import { VISIO_DATA_GRAPHIC_DEFAULT_POSITION } from './data-graphic-place';
import type {
	VisioDataGraphicItemSpec,
	VisioSetDataGraphicEdit,
} from './edit-data-graphic-commands';
import { clearDataGraphic, makeDataGraphicGroup } from './edit-data-graphic-group';
import { graphicCell, graphicMasters, graphicRow } from './edit-data-graphic-sheets';
import { numeric } from './edit-geometry-cells';
import { copy, shapesOf } from './edit-master-add';
import { openEditablePackage, verifyPageRewrite, writeEditedPackage } from './edit-package';
import { serializeEditedXml } from './edit-text';
import type { VisioPackage } from './package';
import { fail, type VisioPackageLimits } from './package-common';
import { indexedPart, related, visioXml } from './parts';
import { attribute, children } from './sheet';

const MASTER_REL = 'http://schemas.microsoft.com/visio/2010/relationships/master';

/** One shape's new graphic, and the identity of the master that lists its items. */
export interface PageGraphic {
	edit: VisioSetDataGraphicEdit;
	graphicUid: string;
}

/** Every shape of a page, those inside groups too, by ID. */
export function graphicPageShapes(root: Element): Map<string, Element> {
	const found = new Map<string, Element>();
	const pending = shapesOf(root).reverse();
	while (pending.length) {
		const shape = pending.pop()!;
		const id = attribute(shape, 'ID') ?? '';
		if (!found.has(id)) found.set(id, shape);
		pending.push(...shapesOf(shape).reverse());
	}
	return found;
}

/** The masters of callouts by the UniqueID of their design. */
export type CalloutMasters = ReadonlyMap<string, string>;
export const calloutKey = (item: VisioDataGraphicItemSpec): string =>
	calloutDefinition(item.kind, item.design).uniqueId;

interface FieldValue {
	label: string;
	text: string;
	number?: number;
}

/** What a Shape Data row of the shape, or of its master, says. */
export function graphicField(
	owner: Element,
	master: Element | undefined,
	name: string,
): FieldValue {
	const row = graphicRow(owner, master, 'Property', name);
	if (!row) fail('EDIT_TARGET_NOT_FOUND', `The shape has no Shape Data row named ${name}.`);
	const value = row!.get('Value');
	const text = (value && attribute(value, 'V')) ?? '';
	const label = row!.get('Label');
	const asNumber = text !== '' && attribute(value!, 'U') !== 'STR' ? Number(text) : NaN;
	return {
		label: (label && attribute(label, 'V')) || name,
		text,
		...(Number.isFinite(asNumber) ? { number: asNumber } : {}),
	};
}

/** Relate the page to the callout masters it uses. Returns the part when it changed. */
async function relateMasters(
	pkg: VisioPackage,
	path: string,
	rels: Element,
	masterIds: ReadonlySet<string>,
): Promise<boolean> {
	const existing = Array.from(rels.getElementsByTagNameNS(rels.namespaceURI, 'Relationship'));
	const ids = new Set(existing.map((rel) => rel.getAttribute('Id') ?? ''));
	const linked = new Set(
		existing
			.filter(
				(rel) =>
					rel.getAttribute('Type') === MASTER_REL && rel.getAttribute('TargetMode') !== 'External',
			)
			.map((rel) => resolvePartPath(path, rel.getAttribute('Target') ?? '')),
	);
	const documentPart = (await related(pkg, '', 'document'))!;
	const mastersPart = (await related(pkg, documentPart, 'masters'))!;
	const masters = children(await visioXml(pkg, mastersPart, 'Masters'), 'Master');
	let changed = false;
	let index = 1;
	for (const masterId of masterIds) {
		const entry = masters.find((item) => attribute(item, 'ID') === masterId)!;
		const part = await indexedPart(pkg, mastersPart, entry, 'master');
		if (linked.has(part)) continue;
		while (ids.has(`rId${index}`)) index++;
		ids.add(`rId${index}`);
		const relationship = rels.ownerDocument!.createElementNS(rels.namespaceURI, 'Relationship');
		relationship.setAttribute('Id', `rId${index}`);
		relationship.setAttribute('Type', MASTER_REL);
		const from = path.split('/').slice(0, -1);
		const to = part.split('/');
		let shared = 0;
		while (shared < from.length && shared < to.length - 1 && from[shared] === to[shared]) shared++;
		relationship.setAttribute(
			'Target',
			[...from.slice(shared).map(() => '..'), ...to.slice(shared)].join('/'),
		);
		rels.appendChild(relationship);
		changed = true;
	}
	return changed;
}

/** The IDs and names of a page, kept while callouts come and go. */
class PageNames {
	private readonly ids = new Set<string>();
	private readonly names = new Set<string>();
	private next = 0;
	constructor(shapes: Iterable<Element>) {
		for (const shape of shapes) {
			this.ids.add(attribute(shape, 'ID') ?? '');
			this.names.add(attribute(shape, 'NameU') ?? '');
		}
	}
	forget(shape: Element): void {
		this.ids.delete(attribute(shape, 'ID') ?? '');
		this.names.delete(attribute(shape, 'NameU') ?? '');
	}
	/** An ID for a callout: that of a callout it replaces, so a selection survives a refresh. */
	id(reuse: string[]): string {
		let id = reuse.shift();
		if (id === undefined) {
			do this.next++;
			while (this.ids.has(String(this.next)));
			id = String(this.next);
		}
		this.ids.add(id);
		return id;
	}
	name(base: string, id: string): string {
		const name = this.names.has(base) ? `${base}.${id}` : base;
		this.names.add(name);
		return name;
	}
}

function writeOwner(
	owner: Element,
	master: Element | undefined,
	{ edit, graphicUid }: PageGraphic,
	callouts: CalloutMasters,
	names: PageNames,
): void {
	const cleared = clearDataGraphic(owner, master);
	for (const shape of cleared) names.forget(shape);
	if (!edit.items.length) return;
	const reuse = cleared.map((shape) => attribute(shape, 'ID') ?? '');
	const size = {
		width: numeric(graphicCell(owner, master, 'Width')),
		height: numeric(graphicCell(owner, master, 'Height')),
	};
	const container = makeDataGraphicGroup(owner, master, size, graphicUid);
	const values = edit.items.map((item) => graphicField(owner, master, item.field));
	const known = values.flatMap((item) => (item.number === undefined ? [] : [item.number]));
	const used = new Map<string, number>();
	for (const [index, item] of edit.items.entries()) {
		const position = item.position ?? VISIO_DATA_GRAPHIC_DEFAULT_POSITION[item.kind];
		const slot = used.get(position) ?? 0;
		used.set(position, slot + 1);
		const { label, ...value } = values[index]!;
		const min = item.min ?? Math.min(0, ...known);
		const id = names.id(reuse);
		container.appendChild(
			importMarkup(
				owner.ownerDocument!,
				owner.namespaceURI!,
				calloutInstanceMarkup({
					id,
					name: names.name(calloutDefinition(item.kind, item.design).name, id),
					masterId: callouts.get(calloutKey(item))!,
					ownerId: edit.shapeId,
					kind: item.kind,
					...(item.design ? { design: item.design } : {}),
					field: item.field,
					label,
					value,
					position,
					slot,
					owner: size,
					min,
					max: item.max ?? Math.max(...known, min + 1),
				}),
			),
		);
	}
}

/** Write the graphics of one page, whose masters the drawing already has. */
export async function writeDataGraphicPage(
	bytes: Uint8Array,
	pageId: string,
	graphics: readonly PageGraphic[],
	callouts: CalloutMasters,
	limits: VisioPackageLimits,
	maxOutput: number,
	deadline: number,
	check: () => void,
): Promise<{ bytes: Uint8Array; changedParts: string[] }> {
	const { pkg, parts, pages } = await openEditablePackage(bytes, limits, check);
	const path = pages.get(pageId)!;
	const root = copy(await visioXml(pkg, path, 'PageContents'));
	const masters = graphicMasters(pkg);
	const shapes = graphicPageShapes(root);
	const names = new PageNames(shapes.values());
	const usedMasters = new Set<string>();
	for (const graphic of graphics) {
		check();
		const owner = shapes.get(graphic.edit.shapeId)!;
		writeOwner(owner, await masters(attribute(owner, 'Master')), graphic, callouts, names);
		for (const item of graphic.edit.items) usedMasters.add(callouts.get(calloutKey(item))!);
	}
	const dirty = new Map<string, Element>([[path, root]]);
	if (usedMasters.size) {
		const part = relationshipsPartFor(path);
		const rels = parts.has(part)
			? copy(await pkg.readXml(part, 'Relationships'))
			: parseXml(`<Relationships xmlns="${NS.rels}"/>`).documentElement;
		if (await relateMasters(pkg, path, rels, usedMasters)) dirty.set(part, rels);
	}
	let total = [...parts.values()].reduce((sum, part) => sum + part.length, 0);
	let nodes = 0;
	if (new Set([...parts.keys(), ...dirty.keys()]).size > limits.maxEntries)
		fail('LIMIT_ENTRIES', 'The edit exceeds the package entry limit.');
	for (const [name, xml] of dirty) {
		const serialized = serializeEditedXml(xml, limits, check);
		nodes += serialized.nodes;
		if (nodes > limits.maxTotalXmlNodes)
			fail('LIMIT_XML_TOTAL', 'Edited XML node total exceeds limit.');
		total += serialized.bytes.length - (parts.get(name)?.length ?? 0);
		if (total > limits.maxTotalBytes) fail('LIMIT_TOTAL', 'Edited package total exceeds limit.');
		parts.set(name, serialized.bytes);
	}
	const output = await writeEditedPackage(parts, maxOutput, deadline, check);
	const known = verifyPageRewrite(output, parts, new Set([path]), dirty, limits, check);
	if (!known) {
		const verified = await openEditablePackage(
			output,
			{ ...limits, maxInputBytes: maxOutput, maxRuntimeMs: Math.max(1, deadline - Date.now()) },
			check,
		);
		await visioXml(verified.pkg, path, 'PageContents');
	}
	return { bytes: output, changedParts: [...dirty.keys()] };
}
