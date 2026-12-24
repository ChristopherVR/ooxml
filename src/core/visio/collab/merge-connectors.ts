// Connectors whose ends no longer lie on the shapes they are glued to: each version moved one of
// the shapes, or a choice took a shape from one version and its connector from the other. They are
// glued again to the same shapes, which lays them out as the editor does after a move.
import type { VisioGlueConnectorEdit } from '../edit-connector-commands';
import { type Value, isMaster, keyOf, pathOf, refIn, sameValue, scopeOf } from './merge-model';
import type { Version } from './merge-read';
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
