// Indexes into the style part. A rule, table, filter or PivotTable names a differential format or
// a number format by its index or id in its own file, so the three versions get one common list
// before anything of them is put together.
import { NS, elements, parseXml } from '../../xml/index';
import { xmlTagAttributes, xmlTagSpans } from '../../xml/tags';
import { RELATIONSHIP_TYPES } from '../../opc/relationship-types';
import { selfContainedXml } from '../read/xml-util';
import { type MergePackage, patchAttributes, type Three } from './merge-package';

/** The text of a part's root and of each of its children, in order. */
export interface TopLevel {
	/** Everything up to and with the start tag of the root. */
	head: string;
	children: { local: string; xml: string }[];
	tail: string;
}

export function topLevel(xml: string): TopLevel {
	const children: TopLevel['children'] = [];
	let depth = 0;
	let from = 0;
	let head = '';
	for (const { tag, start, end } of xmlTagSpans(xml)) {
		if (depth === 0) {
			if (tag.selfClosing) {
				const open = `${xml.slice(0, start)}<${tag.name}${tag.attributes}>`;
				return { head: open, children, tail: `</${tag.name}>` };
			}
			head = xml.slice(0, end);
			depth = 1;
			continue;
		}
		if (tag.closing) {
			depth--;
			if (depth === 0) return { head, children, tail: xml.slice(start) };
			if (depth === 1) children.at(-1)!.xml = xml.slice(from, end);
			continue;
		}
		if (depth === 1) {
			from = start;
			children.push({ local: tag.local, xml: xml.slice(start, end) });
		}
		if (!tag.selfClosing) depth++;
	}
	throw new Error('A part of a version is not complete.');
}

export const joinTopLevel = ({ head, children, tail }: TopLevel): string =>
	head + children.map((child) => child.xml).join('') + tail;

/** The order of the children of a style part (ECMA-376 Part 1, 18.8.39). */
const STYLE_ORDER = [
	'numFmts',
	'fonts',
	'fills',
	'borders',
	'cellStyleXfs',
	'cellXfs',
	'cellStyles',
	'dxfs',
	'tableStyles',
	'colors',
	'extLst',
];

/** Replaces or adds a child, or removes it for no text, at its place in `order`. */
export function setChild(
	root: TopLevel,
	local: string,
	xml: string | undefined,
	order: readonly string[] = STYLE_ORDER,
): void {
	root.children = root.children.filter((child) => child.local !== local);
	if (!xml) return;
	const rank = order.indexOf(local);
	const next = root.children.findIndex((child) => order.indexOf(child.local) > rank);
	root.children.splice(next < 0 ? root.children.length : next, 0, { local, xml });
}

export const stylesPart = (own: MergePackage): string | undefined =>
	own.source.targetOfType(own.main, RELATIONSHIP_TYPES.styles);

/** The children of a child element, each complete with the namespaces it uses. */
function fragmentsOf(xml: string | undefined, local: string): string[] {
	if (!xml) return [];
	const parent = elements(parseXml(xml).documentElement).find((node) => node.localName === local);
	return parent ? elements(parent).map(selfContainedXml) : [];
}

interface NumberFormats {
	/** The code of each id of the file itself. */
	codes: Map<string, string>;
	ids: Map<string, string>;
}

function numberFormats(xml: string): NumberFormats {
	const codes = new Map<string, string>();
	const list = topLevel(xml).children.find((child) => child.local === 'numFmts');
	for (const { tag } of xmlTagSpans(list?.xml ?? '')) {
		if (tag.local !== 'numFmt') continue;
		const attributes = xmlTagAttributes(tag.attributes);
		const [id, code] = [attributes?.get('numFmtId'), attributes?.get('formatCode')];
		if (id !== undefined && code !== undefined) codes.set(id, code);
	}
	return { codes, ids: new Map() };
}

const isDifferential = (name: string) => name === 'dxfId' || name.endsWith('DxfId');

/** Parts that name a format by its index. */
const INDEXED = /\.(?:worksheet|table|pivotTable|pivotCacheDefinition|namedsheetviews)\+xml$/iu;

/** Gives all versions the same lists of differential formats and custom number formats. */
export function alignFormats(versions: Three<MergePackage>): void {
	const styles = versions.map((own) => {
		const part = stylesPart(own);
		const xml = part && own.raw(part);
		return part && xml ? { part, xml } : undefined;
	});
	const shared: string[] = [];
	const codeOf = new Map<string, string>();
	const differential: Map<string, string>[] = [];
	const numbers: Map<string, string>[] = [];
	for (const [at, own] of versions.entries()) {
		const style = styles[at];
		const indexes = new Map<string, string>();
		differential.push(indexes);
		fragmentsOf(style && own.source.text(style.part), 'dxfs').forEach((xml, index) => {
			let to = shared[index] === xml ? index : shared.indexOf(xml);
			if (to < 0) to = shared.push(xml) - 1;
			indexes.set(String(index), String(to));
		});
		const ids = new Map<string, string>();
		numbers.push(ids);
		for (const [id, code] of style ? numberFormats(style.xml).codes : []) {
			let to = codeOf.get(id) === code ? id : undefined;
			to ??= [...codeOf].find(([, known]) => known === code)?.[0];
			if (to === undefined) {
				let free = Number(id);
				while (codeOf.has(String(free))) free = Math.max(free + 1, 164);
				to = String(free);
				codeOf.set(to, code);
			}
			ids.set(id, to);
		}
	}
	const isMoved = (map: ReadonlyMap<string, string>) => [...map].some(([from, to]) => from !== to);
	for (const [at, own] of versions.entries()) {
		const [indexes, ids] = [differential[at]!, numbers[at]!];
		const edit = (_tag: string, name: string, value: string) =>
			isDifferential(name) ? indexes.get(value) : name === 'numFmtId' ? ids.get(value) : undefined;
		if (isMoved(indexes) || isMoved(ids))
			for (const name of [...own.parts.keys()]) {
				if (!INDEXED.test(own.source.contentType(name) ?? '')) continue;
				const next = patchAttributes(own.raw(name)!, edit);
				own.set(name, next);
			}
		const style = styles[at];
		if (!style) continue;
		const root = topLevel(style.xml);
		for (const child of root.children) {
			if (child.local === 'extLst' || child.local === 'dxfs') continue;
			if (child.local === 'tableStyles' ? isMoved(indexes) : isMoved(ids))
				child.xml = patchAttributes(child.xml, edit);
		}
		setChild(
			root,
			'dxfs',
			shared.length
				? `<dxfs xmlns="${NS.x}" count="${shared.length}">${shared.join('')}</dxfs>`
				: undefined,
		);
		const next = joinTopLevel(root);
		if (next !== style.xml) own.set(style.part, next);
	}
}
