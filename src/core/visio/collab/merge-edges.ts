// What an entry needs to be there: the group a shape is in, the shape a formula or a connector
// names, the master and the styles of a shape, the row of formatting that text uses.
import {
	type Value,
	containerOf,
	isScope,
	isShapeNode,
	keyOf,
	nodeOf,
	pathOf,
	presenceOf,
	refIn,
	scopeOf,
	valueIn,
} from './merge-model';
import type { Version } from './merge-read';
import type { ConnectEntry } from './schema';

export interface Edge {
	/** The entry that refers to something. */
	key: string;
	/** The entry that has to be there. */
	target: string;
}

const ROWS = { cp: 'Character', pp: 'Paragraph', tp: 'Tabs', fld: 'Field' } as const;

function* targetsOf(key: string, value: Value, version: Version): Generator<string> {
	const [node, path] = [nodeOf(key), pathOf(key)];
	if (typeof value === 'string') {
		if (node.startsWith('comment:')) {
			const { p, s } = JSON.parse(value) as { p?: string; s?: string };
			if (p !== undefined) yield presenceOf(s === undefined ? p : `${p}/${s}`);
		} else if (path.startsWith('glue/')) {
			const { tk, tc } = JSON.parse(value) as ConnectEntry;
			if (!tk) return;
			const to = `${scopeOf(node)}/${tk}`;
			yield presenceOf(to);
			// A point that the shape itself has, not one of its master.
			const point = /^Connections\.X(\d+)$/.exec(tc)?.[1];
			const row = keyOf(to, `s/Connection/r/${Number(point) - 1}`);
			if (point !== undefined && version.entries.has(row)) yield row;
		} else if (/^(?:RowMap|RefreshConflict)\//.test(path)) {
			yield presenceOf(path.split('/').slice(1, 3).join('/'));
		} else {
			const to = refIn(value);
			if (to !== undefined && path !== 'settings@TopPage' && !path.startsWith('rel/'))
				yield presenceOf(to);
		}
		return;
	}
	if (typeof value !== 'object') return;
	if (value.r)
		for (let i = 1; i < value.r.length; i += 2) yield presenceOf(`${scopeOf(node)}/${value.r[i]}`);
	if (path === 'c/LayerMember')
		for (const member of (valueIn(value) ?? '').split(';')) {
			const layer = refIn(member);
			if (layer !== undefined) yield keyOf(scopeOf(node), `sheet/s/Layer/r/${layer}`);
		}
	if (path === 'x/Text#0')
		for (const [, name, ix] of value.xml!.matchAll(/<(cp|pp|tp|fld)\s+IX\s*=\s*["'](\d+)/g)) {
			const section = ROWS[name as keyof typeof ROWS];
			const row = keyOf(node, `s/${section}/r/${ix}`);
			if (version.entries.has(row)) yield row;
		}
}

/** Every reference in a version to something it has. */
export function edgesOf(version: Version, changed: (key: string) => boolean): Edge[] {
	const edges: Edge[] = [];
	for (const [key, value] of version.entries) {
		for (const target of targetsOf(key, value, version))
			if (version.entries.has(target)) edges.push({ key, target });
		// What was added in a row, a shape or a page that the other version may have removed.
		if (!changed(key)) continue;
		const node = nodeOf(key);
		const container = containerOf(pathOf(key));
		if (container !== undefined && version.entries.has(keyOf(node, container)))
			edges.push({ key, target: keyOf(node, container) });
		if (isShapeNode(node) || (!isScope(node) && node.includes(':')))
			edges.push({ key, target: presenceOf(node) });
		if (isShapeNode(node)) edges.push({ key, target: presenceOf(scopeOf(node)) });
	}
	return edges;
}
