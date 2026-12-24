// Two edits of one drawing for each kind of overlap, made from files that Visio saved. The tests
// merge them; run with `VISIO_MERGE_CASES=<folder>` they are also written there, to open in Visio.
import { readFileSync } from 'node:fs';
import { type VisioEdit, editVsdx } from '../../index';
import { picture } from './random-edits';
import { type Patch, patchPart } from './wide-edits';

export type Step = VisioEdit | ((bytes: Uint8Array) => Promise<Uint8Array>);
export interface MergeCase {
	name: string;
	file: string;
	base?: Step[];
	mine: Step[];
	theirs: Step[];
	/** Where the overlaps are, as kinds of steps; empty when both are combined unasked. */
	places: string[];
}

const page = { pageId: '0' } as const;
const on = (shapeId: string) => ({ ...page, shapeId });
const patch = (path: string, change: Patch) => (bytes: Uint8Array) =>
	patchPart(bytes, path, change);
const swap = (path: string, from: string | RegExp, to: string) =>
	patch(path, (xml) => xml.replace(from, () => to));
const move = (id: string, x: number, y = 3): Step => ({ type: 'move-shape', ...on(id), x, y });
const write = (id: string, text: string): Step => ({ type: 'replace-plain-text', ...on(id), text });
const format = (id: string, fields: object): Step => ({
	type: 'format-shape',
	...on(id),
	...fields,
});
const box = (shapeId: string, x: number): Step => ({
	type: 'create-rectangle',
	...on(shapeId),
	x,
	y: 9,
	width: 1,
	height: 1,
});
const bold = (id: string, expectedText: string, size: number): Step => ({
	type: 'format-text',
	...on(id),
	range: { start: 0, end: 4, expectedText },
	bold: true,
	fontSize: size,
});
/** The commands format no shape inside a group. */
const fillMember = (id: string, color: string): Step =>
	patch('visio/pages/page1.xml', (xml) =>
		xml.replace(
			new RegExp(`<Shape ID=["']${id}["'][^>]*>`),
			(open) => `${open}<Cell N='FillPattern' V='1'/><Cell N='FillBkgnd' V='${color}'/>`,
		),
	);
const data = (id: string, value: string | null): Step => ({
	type: 'set-shape-data',
	...on(id),
	row: 'Cost',
	data: value === null ? null : { label: 'Cost', prompt: '', type: 'string', format: '', value },
});
const drop = (id: string): Step => ({ type: 'delete-shape', ...on(id) });
const newPage = (pageId: string, name: string): Step => ({
	type: 'insert-page',
	pageId,
	afterPageId: '0',
	name,
});
const set = (name: string, value: string): Step => ({
	type: 'import-data-recordset',
	...page,
	name,
	columns: [{ name: 'Name', label: 'Name', type: 'string' }],
	rows: [[value], ['Web']],
});
const comment = (text: string): Step => ({
	type: 'add-comment',
	...on('1'),
	author: 'Ann',
	text,
	date: '2026-01-02T00:00:00Z',
});
const LINKED = 'dynamic-connector-native';
const LANES = 'cross-functional-native';
const DOC = 'visio/document.xml';
const PAGES = 'visio/pages/pages.xml';

export const MERGE_CASES: readonly MergeCase[] = [
	{
		name: 'text-with-rows',
		file: LINKED,
		base: [write('1', 'Start of it')],
		mine: [write('1', 'Mine is this'), bold('1', 'Mine is this', 14)],
		theirs: [write('1', 'Theirs is that'), bold('1', 'Theirs is that', 9)],
		places: ['page shape text'],
	},
	{
		name: 'cells-of-one-shape',
		file: LINKED,
		base: [data('1', 'Before')],
		mine: [
			move('1', 1.5, 7),
			format('1', { fillColor: '#FF0000', lineColor: '#112233' }),
			data('1', 'Mine'),
		],
		theirs: [
			move('1', 2, 7.5),
			format('1', { fillColor: '#00FF00', lineColor: '#445566' }),
			data('1', 'Theirs'),
		],
		places: [
			'page shape connection',
			'page shape connection',
			'page shape data',
			'page shape format',
			'page shape format',
			'page shape position',
		],
	},
	{
		name: 'removed-shape-with-connector',
		file: LINKED,
		mine: [drop('3')],
		theirs: [move('3', 6, 6), write('3', 'Still here')],
		places: ['page shape'],
	},
	{
		name: 'removed-group-with-member-change',
		file: 'group-glued-connector',
		mine: [drop('5'), drop('4')],
		theirs: [fillMember('1', '#0000AA'), fillMember('2', '#00AA00')],
		places: ['page shape'],
	},
	{
		name: 'both-added-with-one-number',
		file: LINKED,
		mine: [
			box('20', 2),
			write('20', 'Mine'),
			{
				type: 'insert-picture',
				...on('21'),
				x: 4,
				y: 9,
				width: 1,
				height: 1,
				image: picture('mine'),
			},
		],
		theirs: [
			box('20', 6),
			write('20', 'Theirs'),
			{
				type: 'insert-picture',
				...on('21'),
				x: 7,
				y: 9,
				width: 1,
				height: 1,
				image: picture('theirs'),
			},
		],
		places: [],
	},
	{
		name: 'one-connector-glued-twice',
		file: LINKED,
		base: [box('20', 2), box('21', 6)],
		mine: [{ type: 'glue-connector', ...on('5'), endpoint: 'end', target: '20' }],
		theirs: [{ type: 'glue-connector', ...on('5'), endpoint: 'end', target: '21' }],
		places: ['page shape connection'],
	},
	{
		name: 'page-names-and-order',
		file: LINKED,
		base: [newPage('9', 'Fourth'), newPage('8', 'Third'), newPage('7', 'Second')],
		mine: [
			{ type: 'rename-page', pageId: '7', name: 'Mine' },
			{ type: 'reorder-page', pageId: '7', index: 0 },
		],
		theirs: [
			{ type: 'rename-page', pageId: '7', name: 'Theirs' },
			{ type: 'reorder-page', pageId: '7', index: 3 },
		],
		places: ['document position', 'page settings'],
	},
	{
		name: 'removed-page-with-change',
		file: 'native-alt-text',
		base: [newPage('7', 'Second')],
		mine: [{ type: 'delete-page', pageId: '7' }],
		theirs: [
			{ type: 'create-rectangle', pageId: '7', shapeId: '1', x: 3, y: 3, width: 1, height: 1 },
			{ type: 'rename-page', pageId: '7', name: 'Kept' },
		],
		places: ['page'],
	},
	{
		name: 'background-page',
		file: 'native-alt-text',
		base: [newPage('7', 'Back'), { type: 'set-page-properties', pageId: '7', background: true }],
		mine: [{ type: 'delete-page', pageId: '7' }],
		theirs: [{ type: 'set-page-properties', ...page, backPageId: '7' }],
		places: ['page'],
	},
	{
		name: 'one-master-edited-in-both',
		file: LINKED,
		mine: [
			{ type: 'edit-document-master', ...page, masterId: '2', format: { fillColor: '#FF0000' } },
		],
		theirs: [
			{ type: 'edit-document-master', ...page, masterId: '2', format: { fillColor: '#0000FF' } },
		],
		places: ['master shape format'],
	},
	{
		name: 'one-style-edited-in-both',
		file: LINKED,
		mine: [patch(DOC, (xml) => xml.replace(/(N=['"]LineWeight['"] V=['"])[^'"]*/, '$10.03'))],
		theirs: [patch(DOC, (xml) => xml.replace(/(N=['"]LineWeight['"] V=['"])[^'"]*/, '$10.06'))],
		places: ['style'],
	},
	{
		name: 'layer-renamed-in-both',
		file: LINKED,
		mine: [
			patch(PAGES, (xml) => xml.replace(/(N=['"]Name(?:Univ)?['"] V=['"])Flowchart/g, '$1Mine')),
		],
		theirs: [
			patch(PAGES, (xml) => xml.replace(/(N=['"]Name(?:Univ)?['"] V=['"])Flowchart/g, '$1Theirs')),
			{ type: 'assign-layers', ...page, shapeIds: ['4'], layerIds: ['0'] },
		],
		places: ['page settings'],
	},
	{
		name: 'data-recordset-removed-and-linked',
		file: LINKED,
		base: [set('Servers', 'Database')],
		mine: [{ type: 'delete-data-recordset', ...page, recordsetId: '1' }],
		theirs: [
			{ type: 'link-data-rows', ...page, recordsetId: '1', links: [{ shapeId: '1', rowId: '1' }] },
		],
		places: ['data'],
	},
	{
		name: 'comment-and-properties',
		file: LINKED,
		base: [comment('Before')],
		mine: [
			swap('visio/comments.xml', 'Before', 'Mine'),
			swap(
				'docProps/core.xml',
				'</cp:coreProperties>',
				'<dc:subject>Mine</dc:subject></cp:coreProperties>',
			),
		],
		theirs: [
			swap('visio/comments.xml', 'Before', 'Theirs'),
			swap(
				'docProps/core.xml',
				'</cp:coreProperties>',
				'<dc:subject>Theirs</dc:subject></cp:coreProperties>',
			),
		],
		places: ['document settings', 'page shape comment'],
	},
	{
		name: 'theme-and-settings',
		file: LANES,
		mine: [
			swap(DOC, '<ProtectShapes>0', '<ProtectShapes>1'),
			patch('visio/theme/theme1.xml', (xml) =>
				xml.replace(/srgbClr val=(["'])\w{6}/, 'srgbClr val=$1AA0000'),
			),
			patch(DOC, (xml) => xml.replace(/(<GlueSettings>)\d+/, '$18')),
		],
		theirs: [
			patch('visio/theme/theme1.xml', (xml) =>
				xml.replace(/srgbClr val=(["'])\w{6}/, 'srgbClr val=$100BB00'),
			),
			patch(DOC, (xml) => xml.replace(/(<GlueSettings>)\d+/, '$11')),
		],
		places: ['document format', 'document settings'],
	},
	{
		name: 'order-of-shapes',
		file: LINKED,
		mine: [{ type: 'reorder-shape', ...on('1'), order: 'front' }],
		theirs: [
			{ type: 'reorder-shape', ...on('1'), order: 'forward' },
			{ type: 'reorder-shape', ...on('1'), order: 'forward' },
		],
		places: ['page position'],
	},
	{
		name: 'groups-of-the-same-shapes',
		file: LINKED,
		base: [box('20', 2), box('21', 4), box('22', 6)],
		mine: [{ type: 'group-shapes', ...on('30'), memberIds: ['20', '21'] }],
		theirs: [{ type: 'group-shapes', ...on('30'), memberIds: ['21', '22'] }],
		places: ['page shape position'],
	},
	{
		name: 'embedded-document-and-picture',
		file: 'word-equation-native',
		base: [
			{ type: 'insert-picture', ...on('9'), x: 2, y: 2, width: 1, height: 1, image: picture('b') },
		],
		mine: [replacePart(/embeddings\/[^/]+\.docx$/, 'mine'), replacePart(/media\/.*png$/, 'mine')],
		theirs: [
			replacePart(/embeddings\/[^/]+\.docx$/, 'theirs'),
			replacePart(/media\/.*png$/, 'theirs'),
		],
		places: ['page shape object', 'page shape picture'],
	},
	{
		name: 'mixed-with-changes-of-one',
		file: LINKED,
		mine: [
			write('1', 'Mine'),
			move('2', 5, 9),
			box('20', 2),
			format('4', { lineColor: '#FF0000' }),
		],
		theirs: [
			write('1', 'Theirs'),
			write('3', 'Only theirs'),
			newPage('7', 'Added'),
			set('Servers', 'x'),
		],
		places: ['page shape text'],
	},
];

/** Other bytes of the same kind for the part whose name matches. */
function replacePart(name: RegExp, text: string): Step {
	return async (bytes) => {
		const { default: JSZip } = await import('jszip');
		const zip = await JSZip.loadAsync(bytes);
		const path = Object.keys(zip.files).find((file) => name.test(file));
		if (!path) throw new Error(`No ${name}`);
		if (path.endsWith('.png')) zip.file(path, picture(text));
		else {
			const inner = await JSZip.loadAsync(await zip.file(path)!.async('uint8array'));
			const document = await inner.file('word/document.xml')!.async('string');
			inner.file(
				'word/document.xml',
				document.replace('</w:body>', `<w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:body>`),
			);
			zip.file(path, await inner.generateAsync({ type: 'uint8array' }));
		}
		return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
	};
}

export async function apply(bytes: Uint8Array, steps: readonly Step[]): Promise<Uint8Array> {
	let next = bytes;
	for (const step of steps)
		next = typeof step === 'function' ? await step(next) : (await editVsdx(next, [step])).bytes;
	return next;
}

/** Takes the marks off a page that say that a person named it, as on a page that Visio just added. */
export const unnamed = (name: string): Step =>
	((bytes: Uint8Array) =>
		patchPart(bytes, 'visio/pages/pages.xml', (xml) =>
			xml.replace(/<Page\b[^>]*>/g, (tag) =>
				tag.includes(`"${name}"`) ? tag.replace(/ IsCustomNameU?="1"/g, '') : tag,
			),
		)) as Step;

/** The three versions of a case. */
export async function versionsOf(item: MergeCase): Promise<[Uint8Array, Uint8Array, Uint8Array]> {
	const native = readFileSync(new URL(`../../__fixtures__/${item.file}.vsdx`, import.meta.url));
	const base = await apply(new Uint8Array(native), item.base ?? []);
	return [base, await apply(base, item.mine), await apply(base, item.theirs)];
}
