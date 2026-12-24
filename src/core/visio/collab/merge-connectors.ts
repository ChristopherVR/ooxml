// Connectors whose ends no longer lie on the shapes they are glued to: each version moved one of
// the shapes, or a choice took a shape from one version and its connector from the other. They are
// glued again to the same shapes, which lays them out as the editor does after a move.
import type { VisioGlueConnectorEdit } from '../edit-connector-commands';
import {
	type Value,
	isMaster,
	isShapeNode,
	keyOf,
	nodeOf,
	pathOf,
	presenceOf,
	refIn,
	sameValue,
	scopeOf,
} from './merge-model';
import type { Version } from './merge-read';
import { formula, isSilent, type Versions } from './merge-units';
import type { DrawingWriter } from './merge-write';
import type { ConnectEntry } from './schema';

type Read = (key: string) => Value | undefined;
const FRAME = ['PinX', 'PinY', 'LocPinX', 'LocPinY', 'Width', 'Height', 'Angle', 'FlipX', 'FlipY'];

/** Whether a node is in the same place on its page in both. */
function samePlace(node: string, a: Read, b: Read): boolean {
	const seen = new Set<string>();
	for (let at: string | undefined = node; at !== undefined && !seen.has(at);) {
		seen.add(at);
		for (const path of ['#parent', ...FRAME.map((name) => `c/${name}`)])
			if (!sameValue(a(keyOf(at, path)), b(keyOf(at, path)))) return false;
		at = refIn(a(keyOf(at, '#parent')));
	}
	return true;
}

/** The path a program gives a connector, and where that puts its text. */
const ROUTE = /^(?:s\/(?:Geometry|Control)(?:$|[/:])|c\/Txt\w+$)/;

/**
 * A connector that one version removed, while in the other it only followed a shape it is glued to,
 * was changed by nobody there: it is gone, as when the shape had stayed. Otherwise the undo of an own
 * connector would leave it standing once somebody moved one of its shapes.
 */
export function forgetReroutes([base, mine, theirs]: Versions): void {
	const then: Read = (key) => base.entries.get(key);
	const isIn = ({ entries }: Version, node: string) => entries.has(presenceOf(node));
	/** The removed connectors, with the shapes they are glued to. */
	const connectors = new Map<string, string[]>();
	for (const key of base.entries.keys()) {
		const node = pathOf(key) === 'c/BeginX' ? nodeOf(key) : '';
		if (isShapeNode(node) && isIn(mine, node) !== isIn(theirs, node)) connectors.set(node, []);
	}
	if (!connectors.size) return;
	for (const [key, value] of base.entries) {
		if (!pathOf(key).startsWith('glue/')) continue;
		const { tk } = JSON.parse(String(value)) as ConnectEntry;
		if (tk) connectors.get(nodeOf(key))?.push(`${scopeOf(nodeOf(key))}/${tk}`);
	}
	for (const side of [mine, theirs]) {
		const { entries } = side;
		const now: Read = (key) => entries.get(key);
		const changed = new Map<string, string[]>();
		for (const key of new Set([...base.entries.keys(), ...entries.keys()])) {
			const node = nodeOf(key);
			if (!connectors.has(node) || !isIn(side, node) || isSilent(key)) continue;
			if (sameValue(then(key), now(key))) continue;
			const keys = changed.get(node);
			if (keys) keys.push(key);
			else changed.set(node, [key]);
		}
		for (const [node, keys] of changed) {
			const isRoute = (key: string): boolean => {
				if (ROUTE.test(pathOf(key))) return true;
				const f = formula(then(key));
				return f !== undefined && f === formula(now(key));
			};
			const hasMoved = connectors.get(node)!.some((shape) => !samePlace(shape, then, now));
			if (!hasMoved || !keys.every(isRoute)) continue;
			for (const key of keys) {
				const value = then(key);
				if (value === undefined) entries.delete(key);
				else entries.set(key, value);
			}
		}
	}
}

/** The glue that has to be laid out again: no version has the end where the drawing has it now. */
export function staleGlue(
	writer: DrawingWriter,
	versions: readonly Version[],
): VisioGlueConnectorEdit[] {
	const { nodes } = writer;
	const now: Read = (key) => nodes.get(key.slice(0, key.indexOf('|')))?.get(pathOf(key));
	const edits: VisioGlueConnectorEdit[] = [];
	for (const [node, paths] of nodes) {
		if (!paths.has('c/BeginX')) continue;
		const scope = scopeOf(node);
		if (isMaster(scope)) continue;
		for (const [path, value] of paths) {
			if (!path.startsWith('glue/')) continue;
			const { fc, tk, tc } = JSON.parse(String(value)) as ConnectEntry;
			const end = fc === 'BeginX' ? 'begin' : fc === 'EndX' ? 'end' : undefined;
			const to = `${scope}/${tk}`;
			if (!end || !tk || !nodes.has(to)) continue;
			const own = [fc, fc.replace('X', 'Y')].map((name) => keyOf(node, `c/${name}`));
			const parent = refIn(paths.get('#parent'));
			const isLaidOut = versions.some(({ entries }) => {
				const then: Read = (key) => entries.get(key);
				return (
					own.every((key) => sameValue(then(key), now(key))) &&
					samePlace(to, now, then) &&
					then(keyOf(node, '#parent')) === now(keyOf(node, '#parent')) &&
					(parent === undefined || samePlace(parent, now, then))
				);
			});
			if (isLaidOut) continue;
			const point = /^Connections\.X(\d+)$/.exec(tc)?.[1];
			edits.push({
				type: 'glue-connector',
				pageId: writer.number(scope)!,
				shapeId: writer.number(node)!,
				endpoint: end,
				target: writer.number(to)!,
				...(point === undefined ? {} : { point: Number(point) - 1 }),
			});
		}
	}
	return edits;
}

/** Lays the ends out again, where the editor can: any other keeps the path one version gave it. */
export async function layOutGlue(
	bytes: Uint8Array,
	edits: readonly VisioGlueConnectorEdit[],
): Promise<Uint8Array> {
	if (!edits.length) return bytes;
	const { editVsdx } = await import('../index');
	try {
		return (await editVsdx(bytes, [...edits])).bytes;
	} catch {
		let next = bytes;
		for (const edit of edits)
			try {
				next = (await editVsdx(next, [edit])).bytes;
			} catch {
				// Visio lays it out when one of its shapes is moved.
			}
		return next;
	}
}
