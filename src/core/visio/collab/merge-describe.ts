// Describes the units of a merge plan for the dialog: where each is and what every version has.
import { type MergeOverlap, type OverlapContent, describeOverlap } from '../../text/merge-overlap';
import { decodeXmlEntities } from '../../xml/lite-doc';
import {
	type Value,
	isMaster,
	isScope,
	isShapeNode,
	keyOf,
	nodeOf,
	pathOf,
	presenceOf,
	refIn,
	scopeOf,
	textOf,
	valueIn,
} from './merge-model';
import { plainNames } from './merge-names';
import { readToken } from './merge-parts';
import type { MergeUnit } from './merge-plan';
import type { Version } from './merge-read';
import type { ConnectEntry } from './schema';
import { labelText } from './merge-text';
import { type Versions, displayName, isSilent, placeOf } from './merge-units';

/** Enough for a preview, which shows a dozen entries that differ. */
const MAX_NAMES = 40;

/** A path as Visio's ShapeSheet names the cell: `Property.Cost.Value`. */
const label = (path: string): string =>
	decodeURIComponent(path.replace(/%(?!2F|25)/g, '%25'))
		.replace(/^sheet\//, '')
		.replace(/(^|\/)[csrx]\//g, '$1')
		.replace(/^settings[@/]|^[@#]/, '')
		.replaceAll('/', '.');

/** The names of the layers a shape is on. */
function layerNames(node: string, value: Value, versions: Versions): string {
	const members = (valueIn(value) ?? '').split(';').map((member) => {
		const cell = `sheet/s/Layer/r/${refIn(member) ?? member}/c/Name`;
		const names = versions.map(({ entries }) => valueIn(entries.get(keyOf(scopeOf(node), cell))));
		return names[1] ?? names[2] ?? names[0] ?? member;
	});
	return `LayerMember: ${members.join('; ')}`;
}

function entryText(
	node: string,
	path: string,
	value: Value,
	versions: Versions,
): string | undefined {
	if (path === 'c/LayerMember') return layerNames(node, value, versions);
	if (/^(?:RowMap|RefreshConflict)\//.test(path))
		return `Shape: ${displayName(path.split('/').slice(1, 3).join('/'), versions)}`;
	if (path.startsWith('glue/')) {
		const { fc, tk } = JSON.parse(String(value)) as ConnectEntry;
		if (!tk) return undefined;
		return `${fc.replace(/X$/, '')}: ${displayName(`${scopeOf(node)}/${tk}`, versions)}`;
	}
	// What follows from the shapes that a connector is glued to.
	if (/_WALKGLUE|_XFTRIGGER|GUARD\(/.test(valueIn(value, 'F') ?? '')) return undefined;
	const target = refIn(value);
	if (target !== undefined && !target.startsWith('rel:'))
		return `${label(path)}: ${displayName(target, versions)}`;
	if (/^(?:#(?:pos|tag|shell)$|rel\/)/.test(path)) return undefined;
	if (path === '@Name') {
		const names = JSON.parse(String(value)) as [string, string][];
		return names
			.filter(([name]) => name === 'Name')
			.map(([, name]) => `Name: ${name}`)
			.join();
	}
	const v = valueIn(value);
	if (v !== undefined) {
		const f = valueIn(value, 'F');
		const shown = decodeXmlEntities(v) ?? v;
		const source = f && f !== 'Inh' && f !== 'No Formula' ? ` (${decodeXmlEntities(f) ?? f})` : '';
		return `${label(path)}: ${shown}${source}`;
	}
	if (typeof value === 'object')
		return value.open === undefined && !/^x\/(?:Text|ForeignData)#/.test(path)
			? `${label(path)}: ${labelText(textOf(value))}`
			: undefined;
	return `${label(path)}: ${String(value).startsWith('@rel:') ? '\uFFFC' : String(value)}`;
}

function contentIn(
	unit: MergeUnit,
	version: Version,
	versions: Versions,
): OverlapContent | undefined {
	const { entries } = version;
	const [first] = unit.elements;
	const isNode = !first!.includes('|');
	const main = isNode && first !== 'props' && first !== 'macros' ? first! : undefined;
	if (main !== undefined && !entries.has(presenceOf(main))) return undefined;
	const present = unit.keys.filter((key) => entries.has(key));
	if (!present.length) return undefined;
	if (first!.endsWith('|order')) return { text: orderIn(unit, version, versions), properties: [] };
	const nodes = [...new Set(present.map(nodeOf))];
	const several = nodes.length > 1;
	const text: string[] = [];
	const properties: string[] = [];
	for (const key of present) {
		const [node, path] = [nodeOf(key), pathOf(key)];
		const value = plainNames(entries.get(key)!, version.names);
		if (path === 'x/Text#0') text.push(labelText(textOf(value)));
		else if (path.startsWith('x/ForeignData#')) text.push('\uFFFC');
		else if (node.startsWith('comment:'))
			text.push(labelText((JSON.parse(String(value)) as { x: string }).x));
		if (isSilent(key)) continue;
		if (/\/theme#\d+$/.test(path)) properties.push(...themeColors(value, version));
		const entry = entryText(node, path, value, versions);
		if (entry)
			properties.push(
				several && isShapeNode(node) ? `${displayName(node, versions)}/${entry}` : entry,
			);
	}
	// A page or a group shows what is on it, a shape or a cell what it says.
	const shapes = nodes.filter(isShapeNode);
	const names = shapes.slice(0, MAX_NAMES).map((node) => {
		const own = entries.get(keyOf(node, 'x/Text#0'));
		return (own && labelText(textOf(own))) || displayName(node, versions);
	});
	if (main !== undefined && shapes.length > 1) return { text: names.join('\n'), properties };
	const named = main !== undefined && !text.join('').trim();
	return { text: named ? displayName(main, versions) : text.join('\n'), properties };
}

/** The colours of a theme, which tell two of them apart. */
function themeColors(value: Value, { parts }: Version): string[] {
	const key = readToken(String(value)).part;
	const path = [...parts.keys].find(([, own]) => own === key)?.[0];
	const xml = (path && parts.text(path)) ?? '';
	const name = /<\w+:theme\b[^>]*\sname\s*=\s*["']([^"']*)/.exec(xml)?.[1];
	const colors = xml.matchAll(
		/<\w+:(dk\d|lt\d|accent\d|hlink|folHlink)>\s*<[^>]*?(?:val|lastClr)\s*=\s*["'](\w{6})["']/g,
	);
	return [`theme: ${name ?? ''}`, ...Array.from(colors, ([, slot, color]) => `${slot}: ${color}`)];
}

/** The names of the shapes of a page from back to front, or of the pages in their order. */
function orderIn(unit: MergeUnit, { entries }: Version, versions: Versions): string {
	return unit.keys
		.filter((key) => pathOf(key) === '#pos' && entries.has(key))
		.sort((a, b) => Number(entries.get(a)) - Number(entries.get(b)))
		.map((key) => displayName(nodeOf(key), versions))
		.join('\n');
}

export function describeUnit(unit: MergeUnit, versions: Versions): MergeOverlap {
	const [first] = unit.elements;
	const isLine = (node: string): boolean =>
		versions.some(({ entries }) => entries.has(keyOf(node, 'c/BeginX')));
	const place = placeOf(first!, unit.keys, versions, isLine);
	// Pages, or masters, that can only be decided on together.
	const scopes = unit.elements.filter(
		(element) =>
			!element.includes('|') && isScope(element) && isMaster(element) === isMaster(first!),
	);
	if (scopes.length > 1)
		place[0] = { ...place[0]!, name: scopes.map((s) => displayName(s, versions)).join(', ') };
	const at = first!.endsWith('|label') ? keyOf(nodeOf(first!), 'x/Text#0') : first!;
	return describeOverlap({
		part: `visio:${at}`,
		path: unit.elements.join('\n'),
		place,
		content: versions.map((version) => contentIn(unit, version, versions)),
		source: versions.map(({ entries }) => {
			const own = unit.keys.filter((key) => entries.has(key));
			return own.length ? own.map((key) => [key, entries.get(key)]) : undefined;
		}),
	});
}
