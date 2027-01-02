/**
 * Copied elements as text for a viewer in another window.
 *
 * The text goes through the clipboard of the system, which other programs can read. It therefore
 * holds the elements and the parts they need (`format.ts`), and nothing about the file they are from:
 * parts get neutral names, pictures and workbooks lose what they say about their file, and only links
 * to the web and to mail addresses stay. When anything else is found, a place on a device above all,
 * there is no text, and a paste takes the text or the picture of the copy instead.
 *
 * @module core/carried/transfer
 */
import JSZip from 'jszip';
import { encodeBase64 } from '../../../digest/base64';
import type { PptxElement } from '../types';
import { parseDataUrlToBytes } from '../utils/data-url-utils';
import { adoptElements } from './adopt';
import { chartDigest } from './chart-digest';
import type { ElementCopySource } from './copy-source';
import type { LeftOutReason } from './detach';
import { carriedPath, isCarriedPath, readCarried, writeCarried, type CarriedPart } from './format';
import { extensionOf, partKind, relationshipKind } from './part-kinds';
import { renameParts, rootedTarget } from './part-names';
import { plainPicture } from '../../../drawingml/plain-picture';
import { plainWorkbook } from '../../../drawingml/plain-picture/plain-workbook';
import { isTransferLink, namesPath } from '../../../drawingml/plain-picture/private-traces';

export { isTransferLink };

/** The most characters of one copy, and the most elements, those in groups included. */
export const MAX_TRANSFER_LENGTH = 24 * 1024 * 1024;
export const MAX_TRANSFER_ELEMENTS = 1000;

/** Elements that hold no file of another program, no clip and no address of a slide. */
export const TRANSFER_TYPES: ReadonlySet<string> = new Set([
	'text',
	'shape',
	'connector',
	'image',
	'picture',
	'table',
	'chart',
	'smartArt',
	'group',
	'ink',
]);

const TRANSFER_PARTS: ReadonlySet<string> = new Set([
	'image',
	'chart',
	'chartEx',
	'chartStyle',
	'chartColorStyle',
	'chartUserShapes',
	'themeOverride',
	'package',
	'diagramData',
	'diagramLayout',
	'diagramQuickStyle',
	'diagramColors',
	'diagramDrawing',
]);

/** Whether `part`, reached by `type`, is of a kind that a copy for another window may hold. */
export const isTransferPart = (type: string, part: string): boolean =>
	TRANSFER_PARTS.has(relationshipKind(type)) &&
	partKind(type, part) !== undefined &&
	(relationshipKind(type) !== 'package' || extensionOf(part) === 'xlsx');

/** What the text holds. */
export interface ElementTransfer {
	readonly v: 1;
	readonly elements: readonly unknown[];
	readonly leftOut: readonly LeftOutReason[];
}

/** Thrown to give up; nothing of it is told to anyone. */
class HasTraces extends Error {}

type Fields = Record<string, unknown>;

/** Fields of the model that hold an address. */
const ADDRESS = /(?:url|href|hyperlink)$/iu;

/** Every element with those in its groups. */
export function* allElements(elements: readonly PptxElement[]): Generator<PptxElement> {
	for (const element of elements) {
		yield element;
		if (element.type === 'group') yield* allElements(element.children);
	}
}

const dataUrl = /^data:([^;,]+)(?:;[^,]*)?,/iu;

function plainDataUrl(url: string): string {
	const type = dataUrl.exec(url)?.[1]?.toLowerCase() ?? '';
	const bytes = parseDataUrlToBytes(url)?.bytes;
	const plain = bytes && plainPicture(type, bytes);
	if (!plain) throw new HasTraces();
	return `data:${type};base64,${encodeBase64(plain)}`;
}

/** Whether an address is one of the web, of the copy itself or of a place in it. */
const isPlainAddress = (address: string): boolean =>
	address === '' || address.startsWith('#') || isCarriedPath(address) || isTransferLink(address);

/** Look at every value of `value`, a private copy, and make its pictures plain. */
function checkValues(value: Fields | unknown[]): void {
	for (const [key, child] of Object.entries(value)) {
		if (typeof child === 'string') {
			if (key === 'carriedParts') continue;
			if (dataUrl.test(child)) (value as Fields)[key] = plainDataUrl(child);
			else if (/^blob:/iu.test(child) || namesPath(child)) throw new HasTraces();
			// Without a scheme it is the name of a file next to the presentation.
			else if (ADDRESS.test(key) && !isPlainAddress(child)) throw new HasTraces();
		} else if (typeof child === 'object' && child !== null) {
			if (ArrayBuffer.isView(child) || child instanceof ArrayBuffer) throw new HasTraces();
			checkValues(child as Fields);
		}
	}
}

/** A carried part without traces; the field of the element that has its bytes is made plain as such. */
async function plainPart(part: CarriedPart): Promise<CarriedPart> {
	if (!isTransferPart(part.type, part.part)) throw new HasTraces();
	if (part.field) return part;
	const bytes = parseDataUrlToBytes(`data:application/octet-stream;base64,${part.data}`)?.bytes;
	if (!bytes) throw new HasTraces();
	const extension = extensionOf(part.part);
	if (extension === 'xml') {
		if (namesPath(new TextDecoder().decode(bytes))) throw new HasTraces();
		return part;
	}
	const type = partKind(part.type, part.part)!.types[extension]!;
	const plain =
		relationshipKind(part.type) === 'package'
			? await plainWorkbook(bytes)
			: plainPicture(type, bytes);
	if (!plain) throw new HasTraces();
	return { ...part, data: encodeBase64(plain) };
}

/** Give the parts of `element` names that say nothing, and take the traces out of them. */
async function plainParts(element: PptxElement): Promise<void> {
	if (element.carriedParts === undefined) return;
	const read = readCarried(element.carriedParts);
	const source = element.relationshipSourcePath;
	if (!read || !isCarriedPath(source)) throw new HasTraces();
	const { header, parts } = read;
	if (header.links.some(({ type, target }) => !isPlainLink(type, target))) throw new HasTraces();
	const key = source!.split('/')[1]!;
	const names = new Map(
		[...parts.keys()].map((part, index) => [
			part,
			carriedPath(key, `part${index + 1}.${extensionOf(part)}`),
		]),
	);
	const nameOf = (part: string): string => {
		const name = names.get(part);
		if (name === undefined) throw new HasTraces();
		return name;
	};
	const plain: CarriedPart[] = [];
	for (const part of parts.values()) {
		plain.push({
			...(await plainPart(part)),
			part: nameOf(part.part),
			relations: part.relations?.map((relation) => ({ ...relation, part: nameOf(relation.part) })),
		});
	}
	renameParts(element, source!, names, rootedTarget);
	const chart = header.chart && element.type === 'chart' ? element.chartData : undefined;
	element.carriedParts = writeCarried(
		{
			v: 1,
			relations: header.relations.map((relation) => ({ ...relation, part: nameOf(relation.part) })),
			links: header.links.map((link) => (link.from ? { ...link, from: nameOf(link.from) } : link)),
			...(chart && { chart: chartDigest(chart) }),
		},
		plain,
	);
}

const isPlainLink = (type: string, target: string): boolean =>
	relationshipKind(type) === 'hyperlink' && isTransferLink(target);

/** The workbook is among the carried parts: here it would be written once more, as numbers. */
function forgetWorkbook(element: PptxElement): void {
	if (element.type !== 'chart' || !element.chartData) return;
	const { embeddedWorkbookData: _cells, externalData, ...data } = element.chartData;
	const { embeddedWorkbookData: _file, ...workbook } = externalData ?? { relId: '' };
	element.chartData = { ...data, ...(externalData && { externalData: workbook }) };
}

/** A copy with no file behind it, for elements that hold everything themselves. */
const noFile = (): Parameters<typeof adoptElements>[2] => ({
	zip: new JSZip(),
	pictureUrl: async () => undefined,
});

/**
 * `elements`, copied from `source`, as text for another window; `undefined` when they cannot go
 * there. It never rejects. The elements given are not changed. `isKnownStyle` tells which table styles
 * every viewer has; the others stay behind.
 */
export async function packElements(
	elements: readonly PptxElement[],
	source: ElementCopySource,
	isKnownStyle: (styleId: string) => boolean,
): Promise<string | undefined> {
	const all = [...allElements(elements)];
	if (all.length === 0 || all.length > MAX_TRANSFER_ELEMENTS) return undefined;
	if (!all.every(({ type }) => TRANSFER_TYPES.has(type))) return undefined;
	try {
		// Into an empty file: so everything the elements need comes along.
		const adopted = await adoptElements(elements, source, noFile(), { left: MAX_TRANSFER_LENGTH });
		if (adopted.elements.length === 0) return undefined;
		const own = [...allElements(adopted.elements)];
		for (const element of own) {
			forgetWorkbook(element);
			await plainParts(element);
		}
		checkValues(adopted.elements);
		const losesStyle = own.some((element) => {
			const id = element.type === 'table' ? element.tableData?.tableStyleId : undefined;
			return id !== undefined && !isKnownStyle(id) && source.tableStyles?.[id] !== undefined;
		});
		const leftOut = [...adopted.leftOut, ...(losesStyle ? (['tableStyle'] as const) : [])];
		const transfer: ElementTransfer = { v: 1, elements: adopted.elements, leftOut };
		const text = JSON.stringify(transfer);
		return text.length <= MAX_TRANSFER_LENGTH ? text : undefined;
	} catch {
		return undefined;
	}
}
