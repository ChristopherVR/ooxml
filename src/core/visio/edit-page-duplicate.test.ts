import { expect, it } from 'vitest';
import JSZip from 'jszip';
import { editVsdx } from './edit';
import { parseVsdx } from './parser';
import { cell, fixture, rectangle, relation, relations, shape } from './test-fixtures';
import { visioPageInsertCommand } from './ui/page-edit';

// Duplicate on the page tab menu (`duplicate: true` on `insert-page`): the copy keeps the source
// page's shapes, connections, sheet and background, gets fresh unique IDs and its own copies of
// owned parts, and leaves the source page and every other part as they were.
const connect =
	'<Connects><Connect FromSheet="3" FromCell="BeginX" FromPart="9" ToSheet="1" ToCell="PinX" ToPart="3"/><Connect FromSheet="3" FromCell="EndX" FromPart="12" ToSheet="2" ToCell="PinX" ToPart="3"/></Connects>';
const source = () =>
	fixture({
		pages: [
			{
				id: '0',
				pageCells: cell('DrawingScale', 2) + cell('PageScale', 1),
				contents: `<Shapes>${shape('1', undefined, 'UniqueID="{11111111-1111-1111-1111-111111111111}"')}${shape('2')}${shape('3', `${cell('BeginX', 1)}${cell('EndX', 3)}`, 'NameU="Dynamic connector"')}${shape('4', cell('PinX', 2) + cell('PinY', 3) + cell('Width', 2) + cell('Height', 1) + rectangle)}</Shapes>${connect}`,
				attributes: 'BackPage="1"',
			},
			{ id: '1', contents: `<Shapes>${shape('1')}</Shapes>`, attributes: 'Background="1"' },
		],
		edit: (zip) => {
			zip.file(
				'visio/pages/_rels/page1.xml.rels',
				relations(
					relation('rIdPkg', 'package', '../embeddings/doc1.docx') +
						relation('rIdImg', 'image', '../media/image1.png'),
				),
			);
			zip.file('visio/embeddings/doc1.docx', new Uint8Array([1, 2, 3]));
			zip.file('visio/media/image1.png', new Uint8Array([4, 5, 6]));
		},
	});

const text = async (zip: JSZip, path: string) => (await zip.file(path)?.async('string')) ?? '';

it('duplicates a page after its source with shapes, connections and sheet intact', async () => {
	const original = await source();
	const snapshot = new Uint8Array(original);
	const model = await parseVsdx(original);
	const command = visioPageInsertCommand(model, '0', true);
	expect(command).toMatchObject({ pageId: '2', name: 'Page 1 (2)', duplicate: true });
	const saved = await editVsdx(original, [command]);
	expect(original).toEqual(snapshot);
	const after = await parseVsdx(saved.bytes);
	expect(after.pages.map((page) => page.id)).toEqual(['0', '2', '1']);
	const [first, copy] = after.pages;
	expect(copy).toMatchObject({
		name: 'Page 1 (2)',
		width: first!.width,
		height: first!.height,
		drawingToPageScale: 0.5,
		isBackground: false,
		backgroundPageId: '1',
	});
	expect(copy!.shapes.map((item) => item.id)).toEqual(first!.shapes.map((item) => item.id));
	expect(copy!.connectors).toEqual(first!.connectors);
	expect(copy!.connectors.length).toBeGreaterThan(0);
});

it('gives the copy fresh unique IDs and its own owned parts, sharing the rest', async () => {
	const original = await source();
	const command = visioPageInsertCommand(await parseVsdx(original), '0', true);
	const zip = await JSZip.loadAsync((await editVsdx(original, [command])).bytes);
	const before = await JSZip.loadAsync(original);
	const pagesRels = await text(zip, 'visio/pages/_rels/pages.xml.rels');
	const copyPath = /Target="([^"]+)"[^>]*\/>(?![\s\S]*Target=)/.exec(
		pagesRels
			.split('<Relationship ')
			.filter((entry) => !/page[12]\.xml/.test(entry))
			.join('<Relationship '),
	)?.[1];
	expect(copyPath).toBeTruthy();
	const copyXml = await text(zip, `visio/pages/${copyPath}`);
	expect(copyXml).not.toContain('UniqueID');
	expect(copyXml).toContain('<Connect FromSheet="3"');
	// The source page keeps its unique ID and its bytes.
	expect(await text(zip, 'visio/pages/page1.xml')).toBe(
		await text(before, 'visio/pages/page1.xml'),
	);
	expect(await text(zip, 'visio/pages/page1.xml')).toContain('UniqueID=');
	// An owned embedded package is copied; a shared picture is cited again.
	const copyRels = await text(zip, `visio/pages/_rels/${copyPath}.rels`);
	const packageTarget = /Id="rIdPkg"[^>]*Target="([^"]+)"|Target="([^"]+)"[^>]*Id="rIdPkg"/.exec(
		copyRels,
	);
	const target = packageTarget?.[1] ?? packageTarget?.[2];
	expect(target).toBeTruthy();
	expect(target).not.toBe('../embeddings/doc1.docx');
	const copied = zip.file(`visio/${target!.replace(/^\.\.\//, '')}`);
	expect(await copied?.async('uint8array')).toEqual(new Uint8Array([1, 2, 3]));
	expect(copyRels).toContain('Target="../media/image1.png"');
	expect(await text(zip, 'visio/pages/_rels/page1.xml.rels')).toBe(
		await text(before, 'visio/pages/_rels/page1.xml.rels'),
	);
});

it('names further copies with the next free number and can edit the copy alone', async () => {
	let bytes = await source();
	for (const expected of ['Page 1 (2)', 'Page 1 (3)']) {
		const command = visioPageInsertCommand(await parseVsdx(bytes), '0', true);
		expect(command.name).toBe(expected);
		bytes = (await editVsdx(bytes, [command])).bytes;
	}
	const model = await parseVsdx(bytes);
	expect(model.pages.map((page) => page.name)).toEqual([
		'Page 1',
		'Page 1 (3)',
		'Page 1 (2)',
		'Page 2',
	]);
	const copy = model.pages.find((page) => page.name === 'Page 1 (2)')!;
	const edited = await editVsdx(bytes, [{ type: 'delete-shape', pageId: copy.id, shapeId: '4' }]);
	const after = await parseVsdx(edited.bytes);
	const ids = (id: string) => after.pages.find((page) => page.id === id)!.shapes.map((s) => s.id);
	expect(ids(copy.id)).not.toContain('4');
	expect(ids('0')).toContain('4');
});
