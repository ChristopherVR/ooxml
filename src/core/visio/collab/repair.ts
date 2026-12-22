// Keeps the room a drawing every peer can open, whoever removed what at the same time as someone
// else used it. Each rule puts back something the drawing still relies on, or removes something
// that only an undo left behind, from what this peer saw leave the room (memory.ts):
//   - a shape keeps the page and group it is in (a removal by an edit leaves a tombstone, which
//     still wins) and the master it is an instance of;
//   - a shape that lost both position and size with an undo of its creation goes whole;
//   - a group whose members are all elsewhere (two people grouped the same shapes) or gone goes,
//     unless it draws something of its own: no command takes an empty group;
//   - a relationship id a shape names is in its page's relationships and means the part its author
//     meant, and the pictures those relationships name are there;
//   - a shape that someone put in a group, or left there, while another took that group apart is
//     in the group around it, or on the page; a deleted group still takes its members with it;
//   - a position counts from the group its shape is in now (repair-frames.ts);
//   - a connector is glued as one person left it, and follows from its ends (repair-lines.ts, which
//     loads for a drawing that has connectors, so it runs with a rebuild only);
//   - the document names the list of masters while there are masters.
// The room format is what released peers write, so they read the result too. Peers that repair at
// once write equal values.
import { masterScope } from './baseline';
import type { RoomMemory } from './memory';
import {
	CONTENT_TYPES,
	MASTERS_CONTENT_TYPE,
	MASTERS_TYPE,
	decoder,
	dirName,
	encoder,
	fromBase64,
	parseRelationships,
	relativeTarget,
	relsPathOf,
	resolveTarget,
	toBase64,
	withOverrides,
} from './package';
import { readRenum } from './read-ids';
import { repairFrames, setParent } from './repair-frames';
import { repairPictures } from './repair-pictures';
import { resolveMasters } from './read-parts';
import { attrOf, escapeAttr, openRoot } from './scan';
import {
	type ShapeEntry,
	type SharedDrawing,
	bodyEntry,
	isRecord,
	masterEntry,
	renumEntry,
	shapeEntry,
	str,
} from './schema';

const scopeOf = (full: string): string => full.slice(0, full.indexOf('/'));

/** Removes a shape with its cells and renumbering, without a tombstone. */
export function dropShape(shared: SharedDrawing, full: string): void {
	shared.shapes.delete(full);
	shared.renum.delete(full);
	for (const key of [...shared.cells.keys()])
		if (key.startsWith(`${full}/`)) shared.cells.delete(key);
}

/** The shapes on pages that are not deleted, by `page/key`. */
export function pageShapes(shared: SharedDrawing): Map<string, ShapeEntry> {
	const out = new Map<string, ShapeEntry>();
	for (const [full, value] of shared.shapes) {
		const entry = shapeEntry(value);
		if (entry && !shared.dead.has(full) && !shared.dead.has(scopeOf(full))) out.set(full, entry);
	}
	for (const [full, entry] of out) {
		// Inside a deleted group: gone with it.
		for (let up = entry.parent, n = 0; up !== undefined && n < 100; n++) {
			const parent = `${scopeOf(full)}/${up}`;
			if (shared.dead.has(parent)) {
				out.delete(full);
				break;
			}
			up = shapeEntry(shared.shapes.get(parent))?.parent;
		}
	}
	return out;
}

const OWN_CONTENT = /^(?:s\/Geometry\b|x\/(?:Text|ForeignData)#)/;
/** Whether a shape has text, geometry or a picture of its own; an instance may inherit them. */
function drawsItself(shared: SharedDrawing, full: string, entry: ShapeEntry): boolean {
	if (/\sMaster(?:Shape)?\s*=/.test(entry.open)) return true;
	for (const key of shared.cells.keys())
		if (key.startsWith(`${full}/`) && OWN_CONTENT.test(key.slice(full.length + 1))) return true;
	return false;
}

/**
 * Where a shape goes whose group was taken apart: the nearest group around it that was not (a
 * deleted one takes it along), or the page. A peer can have written anything, so a group that never
 * was, or that lies in the shape itself, is the page as well.
 */
function groupAround(shared: SharedDrawing, full: string, parent: string): string | undefined {
	const scope = `${scopeOf(full)}/`;
	let around: string | undefined;
	for (let up: string | undefined = parent, n = 0; up !== undefined; n++) {
		if (scope + up === full || n >= 100) return undefined;
		const tombstone: unknown = shared.dead.get(scope + up);
		const entry = shapeEntry(shared.shapes.get(scope + up));
		if (isRecord(tombstone)) up = str(tombstone.up);
		else if (!entry && tombstone === undefined) break;
		else {
			around ??= up;
			up = entry?.parent;
		}
	}
	return around;
}

/** Puts what is in a group that was taken apart where the rest of its members went. */
function leaveUngrouped(shared: SharedDrawing): void {
	for (const [full, value] of [...shared.shapes]) {
		const parent = shapeEntry(value)?.parent;
		if (parent === undefined || shared.dead.has(full)) continue;
		if (isRecord(shared.dead.get(`${scopeOf(full)}/${parent}`)))
			setParent(shared, full, groupAround(shared, full, parent));
	}
}

function repairShapes(shared: SharedDrawing, memory: RoomMemory): boolean {
	let changed = false;
	leaveUngrouped(shared);
	const shapes = pageShapes(shared);
	const parents = new Set<string>();
	for (const [full, { parent }] of shapes)
		if (parent !== undefined) parents.add(`${scopeOf(full)}/${parent}`);
	for (const [full, { open }] of shapes) {
		// A member of an instance inherits every cell it lacks.
		if (attrOf(open, 'MasterShape') !== undefined) continue;
		const [pin, width] = ['PinX', 'Width'].map((n) => memory.at('cells', `${full}/c/${n}`));
		// An instance may well have no size of its own.
		const lost = pin ?? (attrOf(open, 'Master') === undefined ? width : undefined);
		if (!lost) continue;
		if (pin && width && !parents.has(full)) dropShape(shared, full);
		else memory.bring('shapes', full, full, lost.at);
		changed = true;
	}
	for (const group of memory.members.keys()) {
		const entry = shapes.get(group);
		if (parents.has(group) || !entry) continue;
		if (drawsItself(shared, group, entry)) continue;
		dropShape(shared, group);
		changed = true;
	}
	if (changed) return true;
	// A shape that is back (its removal was undone) while someone undid adding it.
	for (const [full, cell] of [...memory.orphans()])
		if (shapes.has(full) && memory.put('cells', cell)) changed = true;
	// A master that a released peer wrote back comes without its shapes.
	const scopes = new Set([...shapes.keys()].map(scopeOf));
	for (const [full] of [...memory.missing('shapes')]) {
		const scope = scopeOf(full);
		if (!scope.startsWith(masterScope('')) || scopes.has(scope) || shared.dead.has(full)) continue;
		if (shared.masters.has(scope.slice(masterScope('').length)))
			changed = memory.bring('shapes', full, full) || changed;
	}
	// A page without its content does not open, whether or not it has shapes.
	for (const page of shared.pages.keys())
		if (!shared.dead.has(page) && memory.put('bodies', page)) changed = true;
	const renum = readRenum(shared);
	const { masters, remap } = resolveMasters(shared, renum);
	const ids = new Set(masters.map((master) => master.id));
	for (const [full, entry] of shapes) {
		const scope = scopeOf(full);
		if (entry.parent !== undefined) {
			const parent = `${scope}/${entry.parent}`;
			if (memory.bring('shapes', parent, parent)) changed = true;
		}
		if (!scope.startsWith(masterScope('')))
			for (const kind of ['pages', 'bodies'] as const) if (memory.put(kind, scope)) changed = true;
		const own = attrOf(entry.open, 'Master');
		if (own === undefined) continue;
		const moved = renum.get(full)?.m;
		const id = moved?.[0] === own ? moved[1] : (remap.get(entry.b ?? '')?.get(own) ?? own);
		const record = JSON.stringify(moved ?? null);
		const seen = memory.seenMasters.get(full);
		const meant = [memory.masters.get(full), seen?.m === record ? seen : undefined].find(
			(item) => item?.id === own,
		);
		const shown = masters.find((master) => master.id === id);
		if (!meant && shown) memory.seenMasters.set(full, { id: own, key: shown.key, m: record });
		if (meant) {
			if (memory.bring('masters', meant.key, masterScope(meant.key))) return true;
			const now = masters.find((master) => master.key === meant.key)?.id;
			if (now !== undefined && now !== id) {
				shared.renum.set(full, { ...renum.get(full), m: [own, now] });
				changed = true;
			}
			if (now !== undefined) continue;
		}
		if (ids.has(id)) continue;
		// Several may have had this id: the last one.
		for (const [key, value] of [...memory.missing('masters')].sort((x, y) => y[2] - x[2])) {
			const at = masterScope(key);
			const given = renumEntry(shared.renum.get(at) ?? memory.at('renum', at)?.value)?.i;
			if ((given?.[1] ?? masterEntry(value)?.id) !== id) continue;
			memory.bring('masters', key, masterScope(key));
			ids.add(id);
			changed = true;
			break;
		}
	}
	return changed;
}

/** The parts that name all others, with the list of masters in them. */
function repairMasterList(shared: SharedDrawing, memory: RoomMemory): void {
	const read = (name: string): string =>
		decoder.decode(fromBase64(str(shared.parts.get(name)) ?? ''));
	const put = (name: string, text: string) =>
		shared.parts.set(name, toBase64(encoder.encode(text)));
	// Without these nothing opens; an undo by a released peer can leave them out.
	for (const part of ['_rels/.rels', CONTENT_TYPES]) memory.put('parts', part);
	const root = parseRelationships(read('_rels/.rels')).find((r) => r.type.endsWith('/document'));
	if (!root) return;
	const documentPath = resolveTarget('', root.target);
	const name = relsPathOf(documentPath);
	memory.put('parts', name);
	const text = read(name);
	const rels = parseRelationships(text);
	const named = rels.some((r) => r.type.endsWith('/masters'));
	for (const field of ['mastersPath', 'mastersOpen', 'mastersClose'])
		if (shared.masters.size || named) memory.put('meta', field);
		else shared.meta.delete(field);
	const path = str(shared.meta.get('mastersPath'));
	if (path === undefined) return;
	const close = text.lastIndexOf('</');
	if (close >= 0 && !named) {
		let id = 'rIdMasters';
		while (rels.some((r) => r.id === id)) id += '_';
		const to = escapeAttr(relativeTarget(dirName(documentPath), path));
		put(
			name,
			`${text.slice(0, close)}<Relationship Id="${id}" Type="${MASTERS_TYPE}" Target="${to}"/>${text.slice(close)}`,
		);
	}
	const types = read(CONTENT_TYPES);
	if (types && !types.includes(`/${path}`))
		put(CONTENT_TYPES, withOverrides(types, MASTERS_CONTENT_TYPE, [path]));
}

/** Puts back what shapes rely on and takes away what is left over. */
export function settleShapes(shared: SharedDrawing, memory: RoomMemory): void {
	// What comes back can rely on something else in turn (a shape in a group on a page).
	// A pass puts back one master at most, so many removed at once need as many passes.
	const passes = 20 + [...memory.missing('masters')].length;
	for (let n = 0; n < passes && repairShapes(shared, memory); n++);
}

/** Applies every rule to `shared`. Run it inside one transaction. */
export function repairDrawing(shared: SharedDrawing, memory: RoomMemory): void {
	settleShapes(shared, memory);
	const shapes = pageShapes(shared);
	repairFrames(shared, memory, shapes);
	repairPictures(shared, memory, shapes);
	repairMasterList(shared, memory);
	// A page that was empty when its part was written has no list to put shapes in.
	for (const page of new Set([...pageShapes(shared).keys()].map(scopeOf))) {
		const body = bodyEntry(shared.bodies.get(page));
		const shell = body && openRoot(body.shell);
		if (shell !== undefined && shell !== body!.shell) shared.bodies.set(page, { ...body!, shell });
	}
}
