// Random edits for the collaboration tests, with a model of what each touches, and the facts a
// package states about its shapes. Items are told apart by name (ids can be renumbered).
import { crc32 } from 'node:zlib';
import JSZip from 'jszip';
import { type VisioEdit, editVsdx } from '../../index';
import { DrawingKeys } from '../keys';
import { parseRelationships, resolveTarget } from '../package';
import { attrOf } from '../scan';
import { type DrawingSnapshot, type PageSnapshot, snapshotDrawing } from '../snapshot';
import { addMaster, masterShape } from './masters';

/** A small seeded generator (mulberry32): the same seed gives the same run everywhere. */
export function generator(seed: number): (below: number) => number {
	let a = seed >>> 0;
	return (below) => {
		a = (a + 0x6d2b79f5) >>> 0;
		let t = Math.imul(a ^ (a >>> 15), 1 | a);
		t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
		return ((t ^ (t >>> 14)) >>> 0) % below;
	};
}

export interface Shape {
	name: string;
	id: string;
	page: string;
	/** Names of the groups it is in, innermost first. */
	groups: string[];
	group: boolean;
	pin: string;
	width: string;
	text: string;
	/** Whether it has a text element: the edit command writes into an existing one only. */
	writable: boolean;
	master: string;
	/** Hash of the picture it shows. */
	picture: string;
	rel: string;
	/** Names of the shapes it is glued to; none for a shape that is no connector. */
	glued: string[];
	line: boolean;
}
const read = (bytes: Uint8Array): Promise<DrawingSnapshot> =>
	snapshotDrawing(bytes, new DrawingKeys('reader'));
const nameOf = (xml: string): string => attrOf(/^<[^>]*>/.exec(xml)![0], 'NameU') ?? '';

/** What the package says, and every fault a program that opens it would meet. */
export async function facts(bytes: Uint8Array) {
	const faults: string[] = [];
	const drawing = await read(bytes);
	const zip = await JSZip.loadAsync(bytes);
	const types = await zip.file('[Content_Types].xml')!.async('string');
	const media = new Map(drawing.media.map((m) => [m.path, m.hash]));
	const masters = new Map(drawing.masters.map((m) => [m.id, nameOf(m.xml)]));
	const pages = new Map<string, PageSnapshot>();
	const shapes = new Map<string, Shape>();
	for (const file of zip.file(/^visio\/_rels\/document\.xml\.rels$/))
		for (const rel of parseRelationships(await file.async('string')))
			if (!rel.external && !zip.file(resolveTarget('visio', rel.target)))
				faults.push(`the document names ${rel.target}, which is missing`);
	if (zip.file('visio/masters/masters.xml') && !drawing.mastersPath)
		faults.push('a list of masters that the document does not name');
	if (drawing.mastersPath && !types.includes(`"/${drawing.mastersPath}"`))
		faults.push('a list of masters without a content type');
	for (const item of [...drawing.pages, ...drawing.masters])
		for (const rel of parseRelationships(item.rels))
			if (!rel.external && !zip.file(resolveTarget(item.path.replace(/\/[^/]*$/, ''), rel.target)))
				faults.push(`${item.path}: ${rel.id} names ${rel.target}, which is missing`);
	if (!drawing.pages.length) faults.push('no page');
	for (const page of drawing.pages) {
		const pageName = attrOf(/^<[^>]*>/.exec(page.xml)![0], 'Name') ?? page.id;
		pages.set(pageName, page);
		const rels = parseRelationships(page.rels);
		const byKey = new Map(page.shapes.map((s) => [s.key, s]));
		for (const shape of page.shapes) {
			const value = (path: string) => {
				const piece = shape.pieces.find((p) => p.path === path);
				return piece ? (attrOf(/^<[^>]*>/.exec(piece.text)![0], 'V') ?? '') : '';
			};
			const name = attrOf(shape.open, 'NameU') ?? shape.id;
			const groups: string[] = [];
			for (let up = shape.parent; up; up = byKey.get(up)?.parent)
				groups.push(attrOf(byKey.get(up)!.open, 'NameU') ?? '');
			const pieces = shape.pieces.map((p) => p.text).join('');
			const rel = /\sr:id="([^"]+)"/.exec(pieces)?.[1] ?? '';
			const target = rels.find((r) => r.id === rel)?.target;
			const path = target && resolveTarget(page.path.replace(/\/[^/]*$/, ''), target);
			const master = attrOf(shape.open, 'Master');
			const at = `${pageName}/${name}`;
			if (!value('c/PinX')) faults.push(`${at} has no position`);
			if (master === undefined && !value('c/Width')) faults.push(`${at} has no size`);
			if (master !== undefined && !masters.has(master))
				faults.push(`${at} has no master ${master}`);
			if (rel && !(path && media.has(path))) faults.push(`${at} has no picture ${rel}`);
			if (shapes.has(name)) faults.push(`${at} is there twice`);
			shapes.set(name, {
				name,
				id: shape.id,
				page: pageName,
				groups,
				group: attrOf(shape.open, 'Type') === 'Group',
				pin: value('c/PinX'),
				width: value('c/Width'),
				text: /<Text[^>]*>([^<]*)/.exec(pieces)?.[1]?.trim() ?? '',
				writable: /<Text[\s/>]/.test(pieces),
				master: master === undefined ? '' : (masters.get(master) ?? ''),
				picture: (path && media.get(path)) ?? '',
				rel,
				line: !!value('c/BeginX'),
				glued: page.connects
					.filter((c) => c.entry.fk === shape.key && byKey.has(c.entry.tk))
					.map((c) => attrOf(byKey.get(c.entry.tk)!.open, 'NameU') ?? ''),
			});
		}
	}
	return { pages, shapes, masters, faults };
}
export type Facts = Awaited<ReturnType<typeof facts>>;

const PNG = Buffer.from(
	'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAABHNCSVQICAgIfAhkiAAAAAFzUkdCAK7OHOkAAAALSURBVAiZY2AAAgAABQABYlUyiAAAAABJRU5ErkJggg==',
	'base64',
);
/** A picture whose bytes differ by `text`. */
export function picture(text: string): Uint8Array {
	const data = Buffer.from(`tEXtid\0${text}`, 'latin1');
	const size = Buffer.alloc(4);
	size.writeUInt32BE(data.length - 4);
	const crc = Buffer.alloc(4);
	crc.writeUInt32BE(crc32(data));
	return new Uint8Array(
		Buffer.concat([PNG.subarray(0, -12), size, data, crc, PNG.subarray(PNG.length - 12)]),
	);
}

export interface Edit {
	what: string;
	/** Names of what it changes: shapes, `page:<name>`, `master:<name>`. */
	writes: string[];
	/** What goes for good with it, and what goes when it is undone. */
	removes?: string[];
	adds?: string;
	change: (bytes: Uint8Array) => Promise<Uint8Array>;
}

type Patch = (text: string) => string;
async function patchZip(
	bytes: Uint8Array,
	change: (zip: JSZip) => Promise<void>,
): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(bytes);
	await change(zip);
	return zip.generateAsync({ type: 'uint8array' });
}
const patchPage = (bytes: Uint8Array, page: PageSnapshot, patch: Patch): Promise<Uint8Array> =>
	patchZip(bytes, async (zip) => {
		zip.file(page.path, patch(await zip.file(page.path)!.async('string')));
	});
/** Where the element of shape `id` starts and ends. */
function span(xml: string, id: string): [number, number] {
	const start = xml.search(new RegExp(`<Shape [^>]*?\\bID="${id}"`));
	let depth = 0;
	for (const tag of xml.slice(start).matchAll(/<Shape\s[^>]*?(\/?)>|<\/Shape>/g)) {
		if (tag[0].startsWith('</')) depth--;
		else if (!tag[1]) depth++;
		if (!depth) return [start, start + tag.index + tag[0].length];
	}
	throw new Error(`No shape ${id}`);
}
const named =
	(id: string, name: string): Patch =>
	(xml) =>
		xml.replace(new RegExp(`(<Shape [^>]*?\\bID="${id}")`), `$1 NameU="${name}"`);
const insertShape =
	(shape: string): Patch =>
	(xml) =>
		/<Shapes\s*\/>/.test(xml)
			? xml.replace(/<Shapes\s*\/>/, () => `<Shapes>${shape}</Shapes>`)
			: xml.includes('</Shapes>')
				? xml.replace(/<\/Shapes>(?![\s\S]*<\/Shapes>)/, () => `${shape}</Shapes>`)
				: xml.includes('</PageContents>')
					? xml.replace('</PageContents>', () => `<Shapes>${shape}</Shapes></PageContents>`)
					: xml.replace(/\/>\s*$/, () => `><Shapes>${shape}</Shapes></PageContents>`);

/**
 * One random edit that concerns connectors, through the edit commands: what a connector needs
 * follows from the shapes it is glued to, so they change together.
 */
function connectorEdit(f: Facts, name: string, next: (below: number) => number): Edit | undefined {
	const pick = <T>(list: readonly T[]): T | undefined => list[next(list.length || 1)];
	const pageName = pick([...f.pages.keys()])!;
	const pageId = f.pages.get(pageName)!.id;
	const own = [...f.shapes.values()].filter((s) => s.page === pageName);
	const top = own.filter((s) => !s.groups.length && !s.master && !s.picture);
	const boxes = top.filter((s) => !s.line);
	const id = String(Math.max(0, ...own.map((s) => Number(s.id))) + 1);
	const inside = (s: Shape) => own.filter((o) => o.groups.includes(s.name)).map((o) => o.name);
	/** A shape, what is in it and the connectors that follow it. */
	const reach = (s: Shape) => {
		const names = [s.name, ...inside(s)];
		return [
			...names,
			...own.filter((o) => o.glued.some((g) => names.includes(g))).map((o) => o.name),
		];
	};
	const edit = (
		what: string,
		writes: string[],
		edits: VisioEdit[],
		more: Partial<Edit> = {},
	): Edit => ({
		what,
		writes,
		...more,
		change: async (bytes) => (await editVsdx(bytes, edits)).bytes,
	});
	const at = () => ({ x: 1 + next(80) / 8, y: 1 + next(60) / 8 });
	const target = pick(top);
	const box = pick(boxes);
	const connector = pick(top.filter((s) => s.line));
	const route = (['straight', 'straight', 'right-angle', 'curved'] as const)[next(4)]!;
	switch (next(9)) {
		case 0:
		case 1: {
			const other = pick(boxes.filter((s) => s !== box));
			if (!box || !other) return undefined;
			const created = edit(
				`connect ${box.name} to ${other.name} as ${name} (${route})`,
				[name],
				[
					{
						type: 'create-line',
						pageId,
						shapeId: id,
						beginX: 1,
						beginY: 1,
						endX: 3,
						endY: 2,
						route,
						connect: { begin: box.id, end: other.id },
					},
				],
			);
			return {
				...created,
				adds: name,
				change: async (bytes) =>
					patchPage(await created.change(bytes), f.pages.get(pageName)!, named(id, name)),
			};
		}
		case 2:
		case 3:
		case 4:
			if (!target) return undefined;
			return edit(`move ${target.name}`, reach(target), [
				{ type: 'move-shape', pageId, shapeId: target.id, ...at() },
			]);
		case 5: {
			const members = [box, pick(boxes.filter((s) => s !== box))].filter((s) => s !== undefined);
			if (members.length < 2) return undefined;
			const names = members.map((s) => s.name);
			const between = top.filter(
				(s) => s.line && s.glued.length === 2 && s.glued.every((g) => names.includes(g)),
			);
			members.push(...between);
			const created = edit(
				`group ${members.map((s) => s.name).join()} as ${name}`,
				[name, ...members.map((s) => s.name)],
				[{ type: 'group-shapes', pageId, shapeId: id, memberIds: members.map((s) => s.id) }],
			);
			return {
				...created,
				change: async (bytes) =>
					patchPage(await created.change(bytes), f.pages.get(pageName)!, named(id, name)),
			};
		}
		case 6: {
			const group = pick(top.filter((s) => s.group && inside(s).length));
			if (!group) return undefined;
			if (next(2))
				return edit(`ungroup ${group.name}`, reach(group), [
					{ type: 'ungroup-shape', pageId, shapeId: group.id },
				]);
			return edit(`turn ${group.name}`, reach(group), [
				{ type: 'rotate-shape', pageId, shapeId: group.id, angle: next(12) / 4 },
			]);
		}
		case 7: {
			const to = pick(boxes.filter((s) => !connector?.glued.includes(s.name)));
			if (!connector) return undefined;
			if (next(2) || !to)
				return edit(
					`make ${connector.name} ${route}`,
					[connector.name],
					[{ type: 'set-connector-route', pageId, shapeId: connector.id, route }],
				);
			const endpoint = next(2) ? 'begin' : 'end';
			return edit(
				`glue the ${endpoint} of ${connector.name} to ${to.name}`,
				[connector.name],
				[{ type: 'glue-connector', pageId, shapeId: connector.id, endpoint, target: to.id }],
			);
		}
		default:
			if (!target || target.group) return undefined;
			return edit(
				`delete ${target.name}`,
				reach(target),
				[{ type: 'delete-shape', pageId, shapeId: target.id }],
				{ removes: [target.name] },
			);
	}
}

/**
 * One random edit of a package that says `f`, or undefined when the kind drawn does not apply.
 * `connectors` draws half of them from {@link connectorEdit}, and leaves out what changes the
 * package behind a connector's back.
 */
export function randomEdit(
	f: Facts,
	name: string,
	next: (below: number) => number,
	connectors = false,
): Edit | undefined {
	if (connectors && next(4)) return connectorEdit(f, name, next);
	const pick = <T>(list: readonly T[]): T | undefined => list[next(list.length || 1)];
	const pageName = pick([...f.pages.keys()])!;
	const page = f.pages.get(pageName)!;
	const all = [...f.shapes.values()];
	const own = all.filter((s) => s.page === pageName);
	const top = own.filter((s) => !s.groups.length);
	const shape = pick(all);
	const pageId = page.id;
	const id = String(Math.max(0, ...own.map((s) => Number(s.id))) + 1);
	const x = 1 + next(80) / 8;
	const create = async (
		bytes: Uint8Array,
		shapeId: string,
		edits: Parameters<typeof editVsdx>[1],
	) => patchPage((await editVsdx(bytes, edits)).bytes, page, named(shapeId, name));
	const inside = (s: Shape) => all.filter((o) => o.groups.includes(s.name)).map((o) => o.name);
	const of = (s: Shape) => f.pages.get(s.page)!;
	const kind = next(16);
	if (connectors && (kind === 2 || kind === 3 || kind === 9)) return undefined;
	switch (kind) {
		case 0:
		case 1:
			return {
				what: `add ${name} on ${pageName}`,
				writes: [name],
				adds: name,
				change: (bytes) =>
					create(bytes, id, [
						{ type: 'create-rectangle', pageId, shapeId: id, x, y: 2, width: 1, height: 1 },
					]),
			};
		case 2:
		case 3: {
			if (!shape) return undefined;
			return {
				what: `delete ${shape.name}`,
				writes: [shape.name, ...inside(shape)],
				removes: [shape.name, ...inside(shape)],
				change: (bytes) =>
					patchPage(bytes, of(shape), (xml) => {
						const [from, to] = span(xml, shape.id);
						return xml.slice(0, from) + xml.slice(to);
					}),
			};
		}
		case 4:
		case 5:
			if (!shape || (connectors && (shape.line || !shape.groups.length))) return undefined;
			return {
				what: `move ${shape.name} to ${x}`,
				writes: [shape.name],
				change: (bytes) =>
					patchPage(bytes, of(shape), (xml) => {
						const [from, to] = span(xml, shape.id);
						const moved = xml
							.slice(from, to)
							.replace(/<Cell N="PinX"[^>]*>/, `<Cell N="PinX" V="${x}"/>`);
						return xml.slice(0, from) + moved + xml.slice(to);
					}),
			};
		case 6: {
			const target = pick(top.filter((s) => !s.group && !s.master && !s.picture && s.writable));
			if (!target) return undefined;
			return {
				what: `write ${name} in ${target.name}`,
				writes: [target.name],
				change: async (bytes) =>
					(
						await editVsdx(bytes, [
							{ type: 'replace-plain-text', pageId, shapeId: target.id, text: name },
						])
					).bytes,
			};
		}
		case 7:
		case 8: {
			const target = pick(top);
			if (!target || top.length < 2) return undefined;
			const order = next(2) ? 'front' : 'back';
			// Two neighbours that change places: either can be the one that moved.
			const at = top.indexOf(target);
			const beside = order === 'front' ? top.length - 2 - at : at - 1;
			const other = beside === 0 ? top[order === 'front' ? at + 1 : at - 1] : undefined;
			return {
				what: `send ${target.name} to the ${order}`,
				writes: [target.name, ...(other ? [other.name] : [])],
				change: (bytes) =>
					patchPage(bytes, page, (xml) => {
						const [from, to] = span(xml, target.id);
						const rest = xml.slice(0, from) + xml.slice(to);
						const at =
							order === 'back' ? rest.indexOf('<Shapes>') + 8 : rest.lastIndexOf('</Shapes>');
						return rest.slice(0, at) + xml.slice(from, to) + rest.slice(at);
					}),
			};
		}
		case 9: {
			const members = top.filter((s) => !s.group && !s.master && !s.picture).slice(-2);
			if (members.length < 2) return undefined;
			return {
				what: `group ${members.map((s) => s.name).join()} as ${name}`,
				writes: [name, ...members.map((s) => s.name)],
				change: (bytes) =>
					create(bytes, id, [
						{ type: 'group-shapes', pageId, shapeId: id, memberIds: members.map((s) => s.id) },
					]),
			};
		}
		case 10: {
			const target = pick(top.filter((s) => s.group && inside(s).length));
			if (!target) return undefined;
			return {
				what: `ungroup ${target.name}`,
				writes: [target.name, ...inside(target)],
				change: async (bytes) =>
					(await editVsdx(bytes, [{ type: 'ungroup-shape', pageId, shapeId: target.id }])).bytes,
			};
		}
		case 11: {
			const used = new Set(all.map((s) => s.master));
			const unused = [...f.masters].find(([, master]) => !used.has(master));
			if (unused && next(2))
				return {
					what: `remove master ${unused[1]}`,
					writes: [`master:${unused[1]}`],
					change: (bytes) => dropMaster(bytes, unused[0]),
				};
			const masterId = String(Math.max(1, ...[...f.masters.keys()].map(Number)) + 1);
			return {
				what: `add master ${name}`,
				writes: [`master:${name}`],
				change: (bytes) =>
					patchZip(bytes, async (zip) => {
						await addMaster(zip, {
							id: masterId,
							unique: `{${name}}`,
							shapes: masterShape('5', 1),
						});
						const list = 'visio/masters/masters.xml';
						const xml = await zip.file(list)!.async('string');
						zip.file(list, xml.replace(`NameU="M${masterId}"`, `NameU="${name}"`));
					}),
			};
		}
		case 12: {
			const master = pick([...f.masters]);
			if (!master) return undefined;
			return {
				what: `use master ${master[1]} in ${name} on ${pageName}`,
				writes: [name],
				adds: name,
				change: (bytes) =>
					patchPage(
						bytes,
						page,
						insertShape(
							`<Shape ID="${id}" NameU="${name}" Type="Shape" Master="${master[0]}"><Cell N="PinX" V="${x}"/></Shape>`,
						),
					),
			};
		}
		case 13:
			return {
				what: `insert picture ${name} on ${pageName}`,
				writes: [name],
				adds: name,
				change: (bytes) =>
					create(bytes, id, [
						{
							type: 'insert-picture',
							pageId,
							shapeId: id,
							x,
							y: 2,
							width: 1,
							height: 1,
							image: picture(name),
						},
					]),
			};
		case 14: {
			const source = pick(top.filter((s) => s.picture));
			if (!source) return undefined;
			const sharing = all.filter((s) => s.page === pageName && s.rel === source.rel);
			if (sharing.length === 1 && next(2))
				return {
					what: `remove picture ${source.name}`,
					writes: [source.name],
					removes: [source.name],
					change: (bytes) => dropPicture(bytes, source.id, page.path),
				};
			return {
				what: `copy picture ${source.name} as ${name}`,
				writes: [name],
				adds: name,
				change: (bytes) =>
					patchPage(bytes, page, (xml) => {
						const [from, to] = span(xml, source.id);
						const copy = xml
							.slice(from, to)
							.replace(`ID="${source.id}"`, `ID="${id}"`)
							.replace(`NameU="${source.name}"`, `NameU="${name}"`);
						return insertShape(copy)(xml);
					}),
			};
		}
		default: {
			const extra = [...f.pages.keys()].filter((p) => p !== 'Page-1');
			const gone = pick(extra);
			if (gone && next(3) === 0)
				return {
					what: `delete page ${gone}`,
					writes: [`page:${gone}`, ...all.filter((s) => s.page === gone).map((s) => s.name)],
					removes: [`page:${gone}`, ...all.filter((s) => s.page === gone).map((s) => s.name)],
					change: async (bytes) =>
						(await editVsdx(bytes, [{ type: 'delete-page', pageId: f.pages.get(gone)!.id }])).bytes,
				};
			const newId = String(Math.max(0, ...[...f.pages.values()].map((p) => Number(p.id))) + 1);
			return {
				what: `add page ${name}`,
				writes: [`page:${name}`],
				adds: `page:${name}`,
				change: async (bytes) =>
					(
						await editVsdx(bytes, [
							{ type: 'insert-page', pageId: newId, afterPageId: pageId, name },
						])
					).bytes,
			};
		}
	}
}

/** Removes a master wherever its part is (a rebuilt package names parts its own way). */
export const dropMaster = (bytes: Uint8Array, id: string): Promise<Uint8Array> =>
	patchZip(bytes, async (zip) => {
		const list = 'visio/masters/masters.xml';
		const relsPath = 'visio/masters/_rels/masters.xml.rels';
		const xml = await zip.file(list)!.async('string');
		const element = new RegExp(`<Master ID="${id}"[\\s\\S]*?</Master>`).exec(xml)![0];
		const relId = /\sr:id="([^"]+)"/.exec(element)![1];
		const rels = await zip.file(relsPath)!.async('string');
		const rel = parseRelationships(rels).find((r) => r.id === relId)!;
		const path = resolveTarget('visio/masters', rel.target);
		zip.file(list, xml.replace(element, ''));
		zip.file(relsPath, rels.replace(rel.text, ''));
		zip.remove(path);
		const types = await zip.file('[Content_Types].xml')!.async('string');
		zip.file(
			'[Content_Types].xml',
			types.replace(new RegExp(`<Override PartName="/${path}"[^>]*/>`), ''),
		);
	});

/** Removes a picture shape with its relationship, and its part when nothing else uses that. */
export const dropPicture = (
	bytes: Uint8Array,
	id: string,
	pagePath?: string,
): Promise<Uint8Array> =>
	patchZip(bytes, async (zip) => {
		const path = pagePath ?? (await read(bytes)).pages[0]!.path;
		const xml = await zip.file(path)!.async('string');
		const [from, to] = span(xml, id);
		const relId = /\sr:id="([^"]+)"/.exec(xml.slice(from, to))![1];
		zip.file(path, xml.slice(0, from) + xml.slice(to));
		const relsPath = path.replace(/([^/]+)$/, '_rels/$1.rels');
		const rels = await zip.file(relsPath)!.async('string');
		const rel = parseRelationships(rels).find((r) => r.id === relId)!;
		zip.file(relsPath, rels.replace(rel.text, ''));
		const media = resolveTarget('visio/pages', rel.target);
		const name = media.replace(/^.*\//, '');
		for (const other of zip.file(/\.rels$/))
			if ((await other.async('string')).includes(`/${name}"`)) return;
		zip.remove(media);
	});
