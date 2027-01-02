import { openZip } from '../opc/zip-limits';
import { parseXml } from '../xml/index';
import { editVsdx, type VisioEdit } from './edit';
import { parseVsdx } from './parser';
import { attribute, children } from './sheet';

/** A recorded edit of `followed-formulas-native.json` or `follower-reach-native.json`. */
export interface RecordedEdit {
	readonly operation: string;
	readonly kind?: string;
	readonly name?: string;
	readonly drawing?: string;
	readonly pageId: string;
	readonly shapeId: string;
	/** `<shape>|<cell>` or `<shape>|<section>|<row>|<cell>`; `null` for a cell Visio removed. */
	readonly changed: Readonly<
		Record<string, { readonly V: string; readonly U?: string; readonly F?: string } | null>
	>;
}

/** The saved cells of page `id`, by the names the recordings use. */
export async function savedCells(bytes: Uint8Array, id: string): Promise<Map<string, Element>> {
	const zip = await openZip(bytes);
	const xml = async (path: string) =>
		parseXml(await zip.file(path)!.async('string')).documentElement;
	const page = children(await xml('visio/pages/pages.xml'), 'Page').find(
		(node) => attribute(node, 'ID') === id,
	)!;
	const link = Array.from(children(page, 'Rel')[0]!.attributes).find(
		(item) => item.localName === 'id',
	)!.value;
	// A relationship is no element of a drawing, which is all that `children` lists.
	const target = Array.from((await xml('visio/pages/_rels/pages.xml.rels')).childNodes)
		.map((node) => node as Element)
		.find((node) => node.localName === 'Relationship' && attribute(node, 'Id') === link);
	const root = await xml(`visio/pages/${attribute(target, 'Target')}`);
	const found = new Map<string, Element>();
	for (const node of Array.from(root.getElementsByTagName('*')).filter(
		({ localName }) => localName === 'Shape',
	)) {
		const shapeId = attribute(node, 'ID');
		for (const item of children(node, 'Cell'))
			found.set(`${shapeId}|${attribute(item, 'N')}`, item);
		for (const part of children(node, 'Section')) {
			const index = attribute(part, 'IX');
			const name = `${attribute(part, 'N')}${index === undefined ? '' : `:${index}`}`;
			for (const row of children(part, 'Row'))
				for (const item of children(row, 'Cell'))
					found.set(
						[
							shapeId,
							name,
							attribute(row, 'N') ?? attribute(row, 'IX') ?? '',
							attribute(item, 'N'),
						].join('|'),
						item,
					);
		}
	}
	return found;
}

/** The command of this editor for a recorded edit. */
export async function recordedCommand(bytes: Uint8Array, item: RecordedEdit): Promise<VisioEdit> {
	const target = { pageId: item.pageId, shapeId: item.shapeId };
	if (item.operation === 'weight') return { type: 'format-shape', ...target, lineWeight: 4 };
	if (item.operation === 'fill') return { type: 'format-shape', ...target, fillColor: '#c8283c' };
	if (item.operation === 'typed-weight')
		return { type: 'set-sheet-cell', ...target, cell: 'LineWeight', formula: '4 pt' };
	if (item.operation === 'typed-width')
		return { type: 'set-sheet-cell', ...target, cell: 'User.Width', formula: '5 in' };
	const page = (await parseVsdx(bytes)).pages.find(({ id }) => id === item.pageId)!;
	const drawn = page.shapes.find(({ id }) => id === item.shapeId)!;
	const { pinX, pinY, angle } = drawn.rotation!;
	if (item.operation.endsWith('move'))
		return { type: 'move-shape', ...target, x: pinX + 2.25, y: pinY + 1 };
	if (item.operation.endsWith('resize'))
		return {
			type: 'resize-shape',
			...target,
			width: drawn.width + 1,
			height: drawn.height,
			anchor: { x: 0, y: 0.5 },
		};
	return { type: 'rotate-shape', ...target, angle: angle + Math.PI / 9 };
}

/**
 * Runs a recorded edit here and lists each cell that is saved differently from Visio: one Visio
 * changed with another value, and one that Visio left alone.
 */
export async function unlikeVisio(bytes: Uint8Array, item: RecordedEdit): Promise<string[]> {
	const before = await savedCells(bytes, item.pageId);
	const saved = await editVsdx(bytes, [await recordedCommand(bytes, item)]);
	const after = await savedCells(saved.bytes, item.pageId);
	const wrong: string[] = [];
	const same = (a: string | undefined, b: string | undefined) =>
		a === b || Math.abs(Number(a) - Number(b)) < 5e-7;
	for (const [name, native] of Object.entries(item.changed)) {
		const own = after.get(name);
		const value = attribute(own, 'V');
		if (native ? !same(value, native.V) : own) wrong.push(`${name}: ${value}, not ${native?.V}`);
		// A formula that Visio keeps stays, and `Inh` marks the refreshed cache of an inherited one.
		if (native?.F === 'Inh' && attribute(own, 'F') !== 'Inh') wrong.push(`${name}: not Inh`);
	}
	for (const [name, node] of after) {
		// The gradient and transparency of a plain fill are stated, which Visio leaves to the style.
		if (name in item.changed || /Fill(Pattern|GradientEnabled|ForegndTrans)$/.test(name)) continue;
		const [was, is] = [attribute(before.get(name), 'V'), attribute(node, 'V')];
		if (!same(was, is)) wrong.push(`${name}: ${is}, which Visio leaves at ${was}`);
	}
	for (const { code } of saved.diagnostics) if (code === 'FORMULA_STALE') wrong.push(code);
	return wrong;
}
