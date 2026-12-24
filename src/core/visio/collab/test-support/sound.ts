// Faults that a program which opens a package would meet, read from the package itself: numbers
// that name nothing, parts without a type or nobody refers to, and things that are there twice.
import { DOMParser } from '@xmldom/xmldom';
import JSZip from 'jszip';
import { parseVsdx } from '../../index';
import { declaredType, parseRelationships, relsPathOf, resolveTarget } from '../package';

const parse = (xml: string, path: string, faults: string[]): Element => {
	const parser = new DOMParser({
		onError: (level: string, message: string) => {
			if (level !== 'warning') faults.push(`${path}: ${message}`);
		},
	} as never);
	return parser.parseFromString(xml, 'text/xml' as never).documentElement as unknown as Element;
};
const all = (root: Element, name: string): Element[] =>
	Array.from(root.getElementsByTagName(name) as unknown as ArrayLike<Element>);
const twice = (list: readonly string[]): string[] =>
	list.filter((item, at) => list.indexOf(item) !== at);
const childrenOf = (element: Element, name: string): Element[] =>
	Array.from(element.childNodes as unknown as ArrayLike<Element>).filter(
		(child) => child.nodeType === 1 && child.localName === name,
	);

export async function faultsIn(bytes: Uint8Array): Promise<string[]> {
	const faults: string[] = [];
	const zip = await JSZip.loadAsync(bytes);
	const text = async (path: string) => (await zip.file(path)?.async('string')) ?? '';
	const names = Object.keys(zip.files).filter((path) => !zip.files[path]!.dir);
	const types = await text('[Content_Types].xml');
	const reached = new Set<string>();
	for (const path of names.filter((name) => name.endsWith('.rels'))) {
		const source =
			path === '_rels/.rels' ? '' : path.replace(/(^|\/)_rels\/([^/]+)\.rels$/, '$1$2');
		if (source && !zip.file(source)) faults.push(`${path} has no part`);
		const rels = parseRelationships(await text(path));
		for (const id of twice(rels.map((rel) => rel.id))) faults.push(`${path} has ${id} twice`);
		for (const rel of rels) {
			if (rel.external) continue;
			const target = resolveTarget(source.split('/').slice(0, -1).join('/'), rel.target);
			reached.add(target);
			if (!zip.file(target)) faults.push(`${path}: ${rel.target} is missing`);
		}
	}
	for (const path of names) {
		if (path.endsWith('.rels') || path === '[Content_Types].xml') continue;
		if (!declaredType(types, path)) faults.push(`${path} has no content type`);
		if (!reached.has(path) && !path.startsWith('custom/')) faults.push(`nothing refers to ${path}`);
		if (!/\.xml$/.test(path)) continue;
		const xml = await text(path);
		if (/["';]@(?!["';])|@rel:|@nameU?:|<!--@/.test(xml))
			faults.push(`${path} holds an unresolved reference`);
		const root = parse(xml, path, faults);
		const ids = new Set(parseRelationships(await text(relsPathOf(path))).map((rel) => rel.id));
		for (const [, id] of xml.matchAll(/\sr:id=["']([^"']+)/g))
			if (!ids.has(id!)) faults.push(`${path}: no relationship ${id}`);
		if (!root) faults.push(`${path} is no XML`);
	}
	const read = async (path: string) => parse((await text(path)) || '<none/>', path, []);
	const document = await read('visio/document.xml');
	const styles = new Set(all(document, 'StyleSheet').map((s) => s.getAttribute('ID')!));
	for (const id of twice(all(document, 'StyleSheet').map((s) => s.getAttribute('ID')!)))
		faults.push(`style ${id} twice`);
	const lists = [
		{ list: await read('visio/masters/masters.xml'), name: 'Master', dir: 'visio/masters' },
		{ list: await read('visio/pages/pages.xml'), name: 'Page', dir: 'visio/pages' },
	];
	const masters = new Map<string, Set<string>>();
	for (const { list, name, dir } of lists) {
		const file = `${dir}/${name.toLowerCase()}s.xml`;
		const rels = parseRelationships(await text(relsPathOf(file)));
		const items = childrenOf(list, name);
		const itemIds = items.map((item) => item.getAttribute('ID')!);
		if (name === 'Page' && !items.some((item) => item.getAttribute('Background') !== '1'))
			faults.push('no page in front');
		for (const id of twice(itemIds)) faults.push(`${name} ${id} twice`);
		const namesOf = (item: Element) => {
			const names = ['Name', 'NameU'].map((key) => item.getAttribute(key)?.toLowerCase());
			return name === 'Page' ? [...new Set(names)] : names.slice(1);
		};
		for (const same of twice(items.flatMap(namesOf).filter((item) => item !== undefined)))
			faults.push(`${name} ${same} is there twice`);
		for (const item of items) {
			const at = `${name} ${item.getAttribute('ID')}`;
			const back = item.getAttribute('BackPage');
			if (back && !itemIds.includes(back)) faults.push(`${at}: no background page ${back}`);
			const rel = childrenOf(item, 'Rel')[0]?.getAttribute('r:id');
			const target = rels.find(({ id }) => id === rel)?.target;
			const path = target && resolveTarget(dir, target);
			const contents = await read(path ?? '');
			const shapes = all(contents, 'Shape');
			const ids = shapes.map((shape) => shape.getAttribute('ID')!);
			if (name === 'Master') masters.set(item.getAttribute('ID')!, new Set(ids));
			for (const id of twice(ids)) faults.push(`${at}: shape ${id} twice`);
			const layers = all(item, 'Section')
				.filter((section) => section.getAttribute('N') === 'Layer')
				.flatMap((section) => childrenOf(section, 'Row').map((row) => row.getAttribute('IX')!));
			for (const id of twice(layers)) faults.push(`${at}: layer ${id} twice`);
			for (const shape of shapes) {
				const on = `${at}, shape ${shape.getAttribute('ID')}`;
				for (const attribute of ['LineStyle', 'FillStyle', 'TextStyle']) {
					const style = shape.getAttribute(attribute);
					if (style && !styles.has(style)) faults.push(`${on}: no ${attribute} ${style}`);
				}
				const master = shape.getAttribute('Master');
				if (master && !masters.has(master)) faults.push(`${on}: no master ${master}`);
				let up: Element | null = shape;
				while (up?.localName === 'Shape' && !up.getAttribute('Master'))
					up = up.parentNode?.parentNode as Element | null;
				const inner = shape.getAttribute('MasterShape');
				const owner = up?.localName === 'Shape' ? up.getAttribute('Master') : undefined;
				if (inner && owner && !masters.get(owner)?.has(inner))
					faults.push(`${on}: no shape ${inner} in master ${owner}`);
				const own = childrenOf(shape, 'Cell').map((cell) => cell.getAttribute('N')!);
				for (const cell of twice(own)) faults.push(`${on}: ${cell} twice`);
				const member = childrenOf(shape, 'Cell').find((c) => c.getAttribute('N') === 'LayerMember');
				for (const layer of (member?.getAttribute('V') ?? '').split(';'))
					if (layer && !layers.includes(layer)) faults.push(`${on}: no layer ${layer}`);
			}
			for (const cell of all(contents, 'Cell'))
				for (const [, id] of (cell.getAttribute('F') ?? '').matchAll(/(?<!\]!)Sheet\.(\d+)/g))
					if (!ids.includes(id!)) faults.push(`${at}: ${cell.getAttribute('F')} names no shape`);
			const ends = all(contents, 'Connect').map((connect) => {
				for (const end of ['FromSheet', 'ToSheet'])
					if (!ids.includes(connect.getAttribute(end)!))
						faults.push(`${at}: a connect names no shape ${connect.getAttribute(end)}`);
				return `${connect.getAttribute('FromSheet')} ${connect.getAttribute('FromCell')}`;
			});
			for (const end of twice(ends)) faults.push(`${at}: ${end} is glued twice`);
		}
	}
	const pages = new Map(
		(await parseVsdx(bytes)).pages.map((page) => [page.id, new Set<string>()] as const),
	);
	for (const page of childrenOf(lists[1]!.list, 'Page')) {
		const rels = parseRelationships(await text('visio/pages/_rels/pages.xml.rels'));
		const rel = childrenOf(page, 'Rel')[0]?.getAttribute('r:id');
		const path = resolveTarget('visio/pages', rels.find(({ id }) => id === rel)?.target ?? '');
		for (const shape of all(await read(path), 'Shape'))
			pages.get(page.getAttribute('ID')!)?.add(shape.getAttribute('ID')!);
	}
	for (const path of names.filter((name) => /(?:comments|recordsets|validation)\.xml$/.test(name)))
		for (const name of ['CommentEntry', 'RowMap', 'IssueTarget'])
			for (const item of all(await read(path), name)) {
				const [page, shape] = ['PageID', 'ShapeID'].map((id) => item.getAttribute(id));
				if (!page || page === '4294967295') continue;
				if (!pages.has(page)) faults.push(`${path}: ${name} names no page ${page}`);
				else if (shape && shape !== '4294967295' && !pages.get(page)!.has(shape))
					faults.push(`${path}: ${name} names no shape ${shape}`);
			}
	return faults;
}
