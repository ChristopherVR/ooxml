// The smallest units a merge of saved drawings offers for a choice: which entries of a shape, page,
// style or of the document change together. A unit is named by the node and a word for the part.
import type { MergeOverlapStep } from '../../text/merge-overlap';
import {
	type Entries,
	type Value,
	isMaster,
	isScope,
	isShapeNode,
	keyOf,
	nodeOf,
	pathOf,
	valueIn,
} from './merge-model';
import type { Version } from './merge-read';
import { attrOf } from './scan';

export type Versions = readonly [base: Version, mine: Version, theirs: Version];

const TEXT = /^(?:x\/Text#|s\/(?:Character|Paragraph|Tabs|Field)(?:$|[/:]))/;
const POSITION =
	/^(?:#parent$|c\/(?:(?:Loc)?Pin[XY]|Width|Height|Angle|Flip[XY]|ResizeMode|Txt\w+)$|s\/(?:Geometry|Connection|ConnectionABCD|Control|Scratch)(?:$|[/:]))/;
const LINE_ENDS =
	/^(?:glue\/|c\/(?:(?:Begin|End)[XY]|(?:Beg|End)Trigger|ShapeRouteStyle|ConLine\w+|ConFixedCode|WalkPreference|GlueType|ObjType)$)/;
const PICTURE = /^(?:x\/ForeignData#|c\/(?:Img\w+|ClippingPath)$)/;
const LINE =
	/^(?:@LineStyle$|c\/(?:Line(?!Style)\w*|Rounding|CompoundType|(?:Begin|End)Arrow\w*|QuickStyleLine\w+)$|s\/LineGradient(?:$|[/:]))/;
const FILL = /^(?:@FillStyle$|c\/(?:Fill\w*|QuickStyleFill\w+)$|s\/FillGradient(?:$|[/:]))/;
const FORMAT =
	/^(?:@TextStyle$|c\/(?:\w*Shdw\w*|Reflection\w*|Glow\w*|SoftEdges\w*|Sketch\w*|Bevel\w*|Rotation\w*|Perspective|DistanceFromGround|KeepTextFlat|QuickStyle\w+|\w*SchemeIndex|ThemeIndex|VerticalAlign|(?:Left|Right|Top|Bottom)Margin|TextBkgnd\w*|TextDirection|DefaultTabStop|UseGroupGradient|Transparency|Gamma|Contrast|Brightness|Sharpen|Blur|Denoise)$)/;
const VIEW =
	/^(?:sheet\/)?(?:@(?:ViewScale|ViewCenter[XY]|UniqueID|ReviewerID|IconUpdate)|settings@TopPage)$/;

/**
 * What no person changes: the view, numbers, thumbnails of masters, tables that a program writes
 * for itself and statistics. Where two versions differ in one, the stored one is taken unasked.
 */
export function isSilent(key: string): boolean {
	const [node, path] = [nodeOf(key), pathOf(key)];
	if (path === '#id' || VIEW.test(path) || path.endsWith('#tag'))
		return !node.startsWith('comment:');
	if (/(?:^|\/)x\/(?:Trigger|Icon)#/.test(path)) return true;
	if (path === '#pos')
		return isMaster(node) || node.startsWith('style:') || node.startsWith('data:');
	if (node === 'doc') return /^(?:Colors|FaceNames)\//.test(path) || path.startsWith('x/EventList');
	if (node === 'props')
		return (
			(path.startsWith('app/') && !/^app\/(?:Manager|Company|HyperlinkBase)$/.test(path)) ||
			/^core\/(?:\w+:)?(?:modified|created|lastModifiedBy|lastPrinted|revision|version)$/.test(
				path,
			) ||
			/^custom\/(?:_VPID_ALTERNATENAMES|BuildNumber\w+|TimeEdited|IsMetric)$/.test(path)
		);
	if (path.startsWith('rel/')) return true;
	return false;
}

const row = (path: string, section: string): string | undefined =>
	new RegExp(`^s/${section}/r/([^/]+)`).exec(path)?.[1];

function sheetUnit(path: string): string {
	const data = row(path, 'Property');
	if (data !== undefined) return `data:${data}`;
	const link = row(path, 'Hyperlink');
	if (link !== undefined) return `link:${link}`;
	const user = row(path, 'User');
	if (user !== undefined) return `user:${user}`;
	if (LINE.test(path)) return 'line';
	if (FILL.test(path)) return 'fill';
	if (FORMAT.test(path)) return 'format';
	if (path === 'c/LayerMember') return 'layer';
	if (/^c\/Lock/.test(path)) return 'protection';
	return 'settings';
}

/** The unit of an entry, given how the shape in question is to be treated. */
export function unitOf(key: string, shape?: ShapeFacts): string {
	const [node, path] = [nodeOf(key), pathOf(key)];
	if (isShapeNode(node)) {
		if (path === '#pos') return `${node.slice(0, node.indexOf('/'))}|order`;
		if (shape?.derived.has(path)) return `${node}|position`;
		if (TEXT.test(path))
			return `${node}|${shape?.label && path.startsWith('x/Text#') ? 'label' : 'text'}`;
		if (POSITION.test(path) || LINE_ENDS.test(path))
			return shape?.line || POSITION.test(path) || path.startsWith('glue/')
				? `${node}|position`
				: `${node}|settings`;
		if (PICTURE.test(path)) return `${node}|picture`;
		if (path === '@Name') return `${node}|name`;
		return `${node}|${sheetUnit(path)}`;
	}
	if (isScope(node)) {
		if (path === '#pos') return isMaster(node) ? 'doc|masters' : 'doc|order';
		if (path === '@Name') return `${node}|name`;
		if (path === '#back' || path === '@Background') return `${node}|background`;
		if (path.startsWith('glue/')) return `${node}|glue`;
		if (path.startsWith('sheet/s/Layer')) return `${node}|layers`;
		return path.startsWith('sheet/')
			? `${node}|sheet-${sheetUnit(path.slice(6))}`
			: `${node}|settings`;
	}
	if (node === 'package') {
		if (path.startsWith('part/')) return key;
		const kind = /\/([^/#]+)#\d+$/.exec(path)?.[1];
		return kind ? `package|${kind}` : key;
	}
	if (node === 'macros' || node.startsWith('style:') || node.startsWith('data:')) return node;
	if (node.startsWith('comment:')) return node;
	return node === 'props' ? 'props' : 'doc|settings';
}

/** What of a shape decides which of its entries belong together. */
export interface ShapeFacts {
	/** A line or connector: its place, its path and its glue follow from its ends. */
	line: boolean;
	/** Both versions kept the formatting rows its text names, so the words alone can be chosen. */
	label: boolean;
	/** Cells that differ only in the value of one formula: it follows from the place and size. */
	derived: ReadonlySet<string>;
}

/** The formula of a cell, if it has one of its own. */
export const formula = (value: Value | undefined): string | undefined => {
	const f = valueIn(value, 'F');
	return f && f !== 'Inh' && f !== 'No Formula' ? f : undefined;
};
const markers = (value: Value | undefined): string =>
	typeof value === 'object' ? (value.xml?.match(/<[^>]*>/g) ?? []).join('') : '';

export function shapeFacts(
	node: string,
	conflicts: readonly string[],
	[base, mine, theirs]: Versions,
): ShapeFacts {
	const derived = new Set<string>();
	let label = true;
	for (const key of conflicts) {
		const path = pathOf(key);
		const [l, r] = [mine.entries.get(key), theirs.entries.get(key)];
		const f = formula(l);
		if (f !== undefined && f === formula(r)) derived.add(path);
		if (!TEXT.test(path)) continue;
		if (path !== 'x/Text#0') label = false;
		else if (markers(l) !== markers(r) || !l || !r) label = false;
		else if (markers(base.entries.get(key) ?? l) !== markers(l)) label = false;
	}
	const line = [base, mine, theirs].some(({ entries }) => entries.has(keyOf(node, 'c/BeginX')));
	return { line, label, derived };
}

const nameIn = (entries: Entries, node: string): string | undefined => {
	const value = entries.get(keyOf(node, '@Name'));
	if (typeof value !== 'string') return undefined;
	const names = new Map(JSON.parse(value) as [string, string][]);
	return names.get('Name') || names.get('NameU');
};
/** The name that Visio shows for a node; the same whichever version a choice falls on. */
export function displayName(node: string, versions: Versions): string {
	if (node.startsWith('data:')) return dataName(node, versions);
	const [base, mine, theirs] = versions;
	for (const { entries } of [mine, theirs, base]) {
		const name = nameIn(entries, node);
		if (name) return name;
	}
	const id = [mine, theirs, base]
		.map(({ entries }) => entries.get(keyOf(node, '#id')))
		.find((value) => value !== undefined);
	return isShapeNode(node) ? `Sheet.${id ?? ''}` : String(id ?? '');
}

const scopeStep = (scope: string, versions: Versions): MergeOverlapStep => ({
	kind: isMaster(scope) ? 'master' : 'page',
	name: displayName(scope, versions),
});

const KINDS: Readonly<Record<string, MergeOverlapStep['kind']>> = {
	label: 'text',
	text: 'text',
	position: 'position',
	line: 'format',
	fill: 'format',
	format: 'format',
	picture: 'picture',
	order: 'position',
	background: 'settings',
	theme: 'format',
	validation: 'validation',
	connections: 'connection',
	solutions: 'data',
	solution: 'data',
};
const PLAIN: MergeOverlapStep = { kind: 'settings' };

/** Where a unit is, for the dialog. */
export function placeOf(
	unit: string,
	keys: readonly string[],
	versions: Versions,
	lines: (node: string) => boolean,
): MergeOverlapStep[] {
	const at = unit.indexOf('|');
	const node = at < 0 ? unit : unit.slice(0, at);
	const word = at < 0 ? '' : unit.slice(at + 1).replace(/^sheet-/, '');
	const whole: MergeOverlapStep = { kind: 'document' };
	if (node === 'macros') {
		const isCode = keys.some((key) => /vbaProject/i.test(key));
		return [{ kind: isCode ? 'macros' : 'ribbon' }];
	}
	if (node === 'props' || (node === 'doc' && word === 'settings')) return [whole, PLAIN];
	if (node === 'doc') return [whole, { kind: KINDS[word] ?? 'settings' }];
	if (node === 'package') {
		if (word.startsWith('part/')) return [whole, { kind: 'object', name: word.slice(5) }];
		return [whole, { kind: KINDS[word] ?? 'object', ...(KINDS[word] ? {} : { name: word }) }];
	}
	if (node.startsWith('style:')) return [{ kind: 'style', name: displayName(node, versions) }];
	if (node.startsWith('data:')) return [{ kind: 'data', name: displayName(node, versions) }];
	if (node.startsWith('comment:')) return commentPlace(node, versions);
	const scope = scopeStep(isShapeNode(node) ? node.slice(0, node.indexOf('/')) : node, versions);
	const shape: MergeOverlapStep[] = isShapeNode(node)
		? [{ kind: 'shape', name: displayName(node, versions) }]
		: [];
	const [kind, name] = word.split(/:(.*)/s);
	if (word === '') return [scope, ...shape];
	if (kind === 'data' || kind === 'link')
		return [scope, ...shape, { kind: 'data', name: rowName(node, kind, name!, versions, unit) }];
	if (kind === 'position' && lines(node)) return [scope, ...shape, { kind: 'connection' }];
	if (kind === 'picture' && keys.some((key) => isObject(key, versions)))
		return [scope, ...shape, { kind: 'object' }];
	return [scope, ...shape, { kind: KINDS[kind!] ?? 'settings' }];
}

const isObject = (key: string, versions: Versions): boolean =>
	versions.some(({ entries }) => {
		const value = entries.get(key);
		return typeof value === 'object' && /ForeignType\s*=\s*["']Object/.test(value.xml ?? '');
	});

function dataName(node: string, versions: Versions): string {
	for (const { entries } of [versions[1], versions[2], versions[0]]) {
		const set = entries.get(keyOf(node, 'set'));
		const name = typeof set === 'object' && attrOf(set.xml ?? '', 'Name');
		if (name) return name;
	}
	return '';
}

function commentPlace(node: string, versions: Versions): MergeOverlapStep[] {
	for (const { entries } of [versions[1], versions[2], versions[0]]) {
		const value = entries.get(keyOf(node, '#tag'));
		if (typeof value !== 'string') continue;
		const { p, s } = JSON.parse(value) as { p?: string; s?: string };
		return [
			...(p === undefined ? [] : [scopeStep(p, versions)]),
			...(s === undefined
				? []
				: [{ kind: 'shape' as const, name: displayName(`${p}/${s}`, versions) }]),
			{ kind: 'comment' },
		];
	}
	return [{ kind: 'comment' }];
}

/** The label of a row of shape data, or the text of a link. */
function rowName(
	node: string,
	kind: string,
	name: string,
	versions: Versions,
	unit: string,
): string {
	const sheet = unit.includes('|sheet-') ? 'sheet/' : '';
	const cells =
		kind === 'data'
			? [`Property/r/${name}/c/Label`]
			: [`Hyperlink/r/${name}/c/Description`, `Hyperlink/r/${name}/c/Address`];
	for (const cell of cells)
		for (const { entries } of [versions[1], versions[2], versions[0]]) {
			const label = valueIn(entries.get(keyOf(node, `${sheet}s/${cell}`)));
			if (label) return label;
		}
	return name;
}
