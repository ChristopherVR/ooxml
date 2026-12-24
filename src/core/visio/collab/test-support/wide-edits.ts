// Edits of every kind to any drawing, for the tests of saved merges, and what a package says cell
// by cell, by the numbers of the file that was opened.
import JSZip from 'jszip';
import { type VisioEdit, type VisioShape, editVsdx, parseVsdx } from '../../index';
import { DrawingKeys } from '../keys';
import { pieceContent } from '../pieces';
import { attrOf, openOf } from '../scan';
import { snapshotDrawing } from '../snapshot';
import { picture } from './random-edits';

type Next = (below: number) => number;
export type Patch = (xml: string) => string;

export async function patchPart(
	bytes: Uint8Array,
	path: string,
	patch: Patch,
): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(bytes);
	const xml = await zip.file(path)?.async('string');
	if (xml === undefined) throw new Error(`No ${path}`);
	const next = patch(xml);
	if (next === xml) throw new Error('Nothing changed.');
	zip.file(path, next);
	return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

const flat = (shapes: readonly VisioShape[]): VisioShape[] =>
	shapes.flatMap((shape) => [shape, ...flat(shape.children)]);

/** One edit drawn at random; throws when the drawing has nothing of that kind to edit. */
export async function wideEdit(
	bytes: Uint8Array,
	name: string,
	next: Next,
	/** Numbers that no other edit has used. */
	fresh: () => string,
): Promise<{ bytes: Uint8Array; what: string }> {
	const drawing = await parseVsdx(bytes);
	const pick = <T>(list: readonly T[]): T => {
		if (!list.length) throw new Error('Nothing to pick from.');
		return list[next(list.length)]!;
	};
	const page = pick(drawing.pages);
	const pageId = page.id;
	const top = page.shapes;
	const shape = pick(next(3) ? top : flat(top));
	const shapeId = shape?.id ?? '';
	const at = () => ({ x: 1 + next(80) / 8, y: 1 + next(60) / 8 });
	const color = `#${(0x100000 + next(0xdfffff)).toString(16).toUpperCase()}`;
	const run = async (what: string, ...edits: VisioEdit[]) => ({
		what,
		bytes: (await editVsdx(bytes, edits)).bytes,
	});
	const patch = async (what: string, path: string, change: Patch) => ({
		what,
		bytes: await patchPart(bytes, path, change),
	});
	const box = () => ({ ...at(), width: 1, height: 1 });
	const id = fresh();
	const kind = next(34);
	switch (kind) {
		case 0:
		case 1:
			return run(`move ${shapeId}`, { type: 'move-shape', pageId, shapeId, ...at() });
		case 2:
			return run(`resize ${shapeId}`, {
				type: 'resize-shape',
				pageId,
				shapeId,
				width: 1 + next(8) / 4,
				height: 1 + next(8) / 4,
			});
		case 3:
			return run(`turn ${shapeId}`, { type: 'rotate-shape', pageId, shapeId, angle: next(6) / 4 });
		case 4:
		case 5:
			return run(`write in ${shapeId}`, {
				type: 'replace-plain-text',
				pageId,
				shapeId,
				text: name,
			});
		case 6:
			return run(`bold in ${shapeId}`, {
				type: 'format-text',
				pageId,
				shapeId,
				range: {
					start: 0,
					end: Math.max(1, Math.floor(shape.text.plainText.trimEnd().length / (1 + next(2)))),
					expectedText: shape.text.plainText,
				},
				bold: next(2) === 0,
				fontSize: 8 + next(6),
			});
		case 7:
			return run(`fill ${shapeId}`, { type: 'format-shape', pageId, shapeId, fillColor: color });
		case 8:
			return run(`line of ${shapeId}`, { type: 'format-shape', pageId, shapeId, lineColor: color });
		case 9:
		case 10:
			return run(`data of ${shapeId}`, {
				type: 'set-shape-data',
				pageId,
				shapeId,
				row: pick(['Cost', 'Owner']),
				data: next(5)
					? { label: 'Cost', prompt: '', type: 'string', format: '', value: name }
					: null,
			});
		case 11:
			return run(`link of ${shapeId}`, {
				type: 'set-shape-hyperlink',
				pageId,
				shapeId,
				hyperlink: { address: `https://example.com/${name}`, subAddress: '', description: name },
			});
		case 12:
		case 13:
			return run(`delete ${shapeId}`, { type: 'delete-shape', pageId, shapeId });
		case 14:
			return run(`add ${id}`, { type: 'create-rectangle', pageId, shapeId: id, ...box() });
		case 15:
			return run(`picture ${id}`, {
				type: 'insert-picture',
				pageId,
				shapeId: id,
				...box(),
				image: picture(pick(['a', 'b', name])),
			});
		case 16:
		case 17: {
			const [begin, end] = [pick(top).id, pick(top).id];
			if (begin === end) throw new Error('One shape.');
			return run(`connect ${begin} to ${end} as ${id}`, {
				type: 'create-line',
				pageId,
				shapeId: id,
				beginX: 1,
				beginY: 1,
				endX: 3,
				endY: 2,
				connect: { begin, end },
			});
		}
		case 18: {
			const memberIds = [...new Set([pick(top).id, pick(top).id])];
			return run(`group ${memberIds.join()} as ${id}`, {
				type: 'group-shapes',
				pageId,
				shapeId: id,
				memberIds,
			});
		}
		case 19:
			return run(`ungroup ${shapeId}`, { type: 'ungroup-shape', pageId, shapeId });
		case 20:
			return run(`layers of ${shapeId}`, {
				type: 'assign-layers',
				pageId,
				shapeIds: [shapeId],
				layerIds: [],
				newLayers: [pick(['Draft', name])],
			});
		case 21:
			return run(`rename page ${pageId}`, { type: 'rename-page', pageId, name: `Page ${name}` });
		case 22:
			return run(`delete page ${pageId}`, { type: 'delete-page', pageId });
		case 23:
			return run(`copy page ${pageId} as ${id}`, {
				type: 'insert-page',
				pageId: id,
				afterPageId: pageId,
				name: `Copy ${pick(['1', name])}`,
				duplicate: next(2) === 0,
			});
		case 24:
			return run(`move page ${pageId}`, {
				type: 'reorder-page',
				pageId,
				index: next(drawing.pages.length),
			});
		case 25:
			return run(`size of page ${pageId}`, {
				type: 'set-page-size',
				pageId,
				width: 8 + next(8),
				height: 8 + next(8),
			});
		case 26:
			return run(`comment on ${shapeId}`, {
				type: 'add-comment',
				pageId,
				...(next(3) ? { shapeId } : {}),
				author: pick(['Ann', 'Bo']),
				text: name,
				date: `2026-01-0${1 + next(9)}T00:00:00Z`,
			});
		case 27:
			return run(`theme of page ${pageId}`, {
				type: 'set-page-theme',
				pageId,
				variant: next(4),
			});
		case 28:
			return run(`background of page ${pageId}`, {
				type: 'set-page-decoration',
				pageId,
				backgroundPageId: id,
				kind: 'border',
				style: 'simple',
				title: name,
			});
		case 29:
			return run(`order of ${shapeId}`, {
				type: 'reorder-shape',
				pageId,
				shapeId,
				order: pick(['front', 'back'] as const),
			});
		case 30: {
			const master = pick(drawing.masters ?? []) as { id: string };
			return run(`master ${master.id}`, {
				type: 'edit-document-master',
				pageId,
				masterId: master.id,
				format: next(2) ? { fillColor: color } : { text: name },
			});
		}
		case 31:
			return patch('a style', 'visio/document.xml', (xml) => {
				const cells = [...xml.matchAll(/<Cell N=['"]LineWeight['"] V=['"][^'"]*['"]/g)];
				const cell = pick(cells);
				return `${xml.slice(0, cell.index)}<Cell N="LineWeight" V="0.0${1 + next(8)}"${xml.slice(cell.index + cell[0].length)}`;
			});
		case 32:
			return run('data recordset', {
				type: 'import-data-recordset',
				pageId,
				name: pick(['Servers', name]),
				columns: [{ name: 'Name', label: 'Name', type: 'string' }],
				rows: [[name], ['b']],
			});
		default: {
			const set = pick(
				(drawing as { dataRecordsets?: { id: string; rows: { id: string }[] }[] }).dataRecordsets ??
					[],
			);
			return run(`link ${shapeId} to data ${set.id}`, {
				type: 'link-data-rows',
				pageId,
				recordsetId: set.id,
				links: [{ shapeId, rowId: pick(set.rows).id }],
			});
		}
	}
}

const rounded = (value: string): string =>
	/^-?\d*\.\d{9,}$/.test(value) ? Number(value).toFixed(8) : value;
/** What a merge works out anew for a connector whose shapes moved. */
const LAID_OUT =
	/^(?:c\/(?:(?:Loc|Txt)?Pin[XY]|Width|Height|Angle|Flip[XY]|(?:Begin|End)[XY])$|s\/(?:Geometry|Control))/;

/**
 * Values and formulas of every cell, the text and the group of every shape by the numbers in the
 * file; numbers for which `known` is false are blanked, as a merge may give them anew.
 */
export async function statedBy(
	bytes: Uint8Array,
	known: (page: string, shape?: string) => boolean,
): Promise<Map<string, string>> {
	const drawing = await snapshotDrawing(bytes, new DrawingKeys('reader'));
	const out = new Map<string, string>();
	for (const page of drawing.pages) {
		if (!known(page.id)) continue;
		out.set(page.id, 'page');
		out.set(`${page.id} name`, attrOf(openOf(page.xml), 'Name') ?? '');
		const ids = new Map(page.shapes.map(({ key, id }) => [key, id]));
		for (const shape of page.shapes) {
			if (!known(page.id, shape.id)) continue;
			const at = `${page.id}/${shape.id}`;
			out.set(at, 'shape');
			const isLine = shape.pieces.some(({ path }) => path === 'c/BeginX');
			const parent = shape.parent && ids.get(shape.parent);
			out.set(`${at} group`, !parent ? 'none' : known(page.id, parent) ? parent : '?');
			for (const { path, kind, text, refs } of shape.pieces) {
				if (kind !== 'leaf' || path === 'c/LayerMember' || path === 'c/Relationships') continue;
				if (isLine && LAID_OUT.test(path)) continue;
				let formula = attrOf(openOf(text), 'F') ?? '';
				for (let i = 1; i < (refs?.length ?? 0); i += 2) {
					const id = ids.get(refs![i]!);
					if (id !== undefined && !known(page.id, id))
						formula = formula.replaceAll(`Sheet.${id}!`, 'Sheet.?!');
				}
				const isCell = path.includes('c/');
				const value = isCell
					? `${rounded(attrOf(openOf(text), 'V') ?? '')} = ${formula}`
					: pieceContent('leaf', text.replace(/\sr:id=(?:"[^"]*"|'[^']*')/g, ''));
				out.set(`${at} ${path}`, value);
			}
		}
	}
	return out;
}
