import { convertMetafileToSvgTree } from 'emf-converter';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { decodePng } from '../drawingml/raster-decode';
import { encodePng } from '../drawingml/raster-encode';
import { createVsdx } from './create-document';
import { editVsdx } from './edit';
import type { VisioPictureInsertEdit } from './edit-metadata-commands';
import { emf, record, setWord } from './emf-admission.test-fixtures';
import { inspectVisioPicture } from './media';
import { VisioPackage } from './package';
import { parseVsdx } from './parser';
import { copySnapshotScene } from './ui/snapshot-scene';
import {
	bmpPicture,
	multiImageTiff,
	pngBmpPicture,
	rleBmpPicture,
	svgPicture,
	tiffPicture,
} from './picture-test-fixtures';

const insertPicture = (image: Uint8Array): VisioPictureInsertEdit => ({
	type: 'insert-picture',
	pageId: '0',
	shapeId: '1',
	x: 1,
	y: 2,
	width: 2,
	height: 1,
	image,
});
const brushEmf = () =>
	emf([record(39, [1, 0, 255, 0]), record(37, [1]), record(43, [10, 10, 90, 90])]);
const decode = new TextDecoder();

describe('Visio picture format round trips', () => {
	it.each([
		['bmp', 'image/bmp', '', bmpPicture()],
		['tiff', 'image/tiff', 'TIFF', tiffPicture(1, false)],
		['tiff', 'image/tiff', 'TIFF', tiffPicture(5)],
		['tiff', 'image/tiff', 'TIFF', tiffPicture(32773)],
		['svg', 'image/svg+xml', '', svgPicture()],
	] as const)(
		'writes and reopens %s media as an editable Foreign bitmap frame',
		async (extension, mime, compression, source) => {
			const inserted = await editVsdx(await createVsdx(), [insertPicture(source)]);
			const part = 'visio/media/image1.' + extension;
			expect(inserted.changedParts).toContain(part);
			const pkg = await VisioPackage.open(inserted.bytes);
			expect(decode.decode(await pkg.readBytes('[Content_Types].xml'))).toContain(
				'Extension="' + extension + '" ContentType="' + mime + '"',
			);
			expect(decode.decode(await pkg.readBytes('visio/pages/page1.xml'))).toContain(
				compression
					? 'ForeignType="Bitmap" CompressionType="' + compression + '"'
					: '<ForeignData ForeignType="Bitmap">',
			);
			const resized = await editVsdx(inserted.bytes, [
				{ type: 'resize-shape', pageId: '0', shapeId: '1', width: 4, height: 2 },
			]);
			const image = copySnapshotScene(await parseVsdx(resized.bytes)).pages[0]?.shapes[0]?.image;
			expect(image).toMatchObject({
				mimeType: extension === 'svg' ? mime : 'image/png',
				pixelWidth: 2,
				pixelHeight: 1,
				width: 4,
				height: 2,
			});
			if (extension !== 'svg') expect(image?.sourceMimeType).toBe(mime);
			if (extension === 'tiff') {
				expect(decodePng(image!.bytes)?.rgb).toEqual(Uint8Array.of(255, 0, 0, 0, 255, 0));
			}
			const reopened = await VisioPackage.open(resized.bytes);
			expect(await reopened.readBytes(part)).toEqual(source);
		},
	);

	const drawn = encodePng(4, 2, new Uint8Array(24).fill(200));
	const relationships = async (bytes: Uint8Array) => [
		...(await (await VisioPackage.open(bytes)).relationships('visio/pages/page1.xml')),
	];

	it('stores a drawn SVG as the PNG Visio shows and draws the original kept beside it', async () => {
		const inserted = await editVsdx(await createVsdx(), [
			{ ...insertPicture(svgPicture()), raster: drawn },
		]);
		expect(inserted.diagnostics?.map(({ code }) => code)).not.toContain('edit-picture-svg-only');
		const pkg = await VisioPackage.open(inserted.bytes);
		const page = decode.decode(await pkg.readBytes('visio/pages/page1.xml'));
		expect(page).toContain('<ForeignData ForeignType="Bitmap" CompressionType="PNG">');
		expect(page).toContain('r:id="rId1"');
		expect(await pkg.readBytes('visio/media/image1.png')).toEqual(drawn);
		expect(await relationships(inserted.bytes)).toMatchObject([
			['rId1', { target: 'visio/media/image1.png' }],
			['rId1Svg', { target: 'visio/media/image2.svg' }],
		]);
		const moved = await editVsdx(inserted.bytes, [
			{ type: 'resize-shape', pageId: '0', shapeId: '1', width: 4, height: 2 },
		]);
		const image = copySnapshotScene(await parseVsdx(moved.bytes)).pages[0]?.shapes[0]?.image;
		expect(image).toMatchObject({
			mimeType: 'image/svg+xml',
			sourceMimeType: 'image/png',
			width: 4,
			height: 2,
		});
		expect(image!.bytes).toEqual(await pkg.readBytes('visio/media/image2.svg'));
	});

	it('shows the PNG when the SVG original is not static artwork', async () => {
		const { bytes } = await editVsdx(await createVsdx(), [
			{ ...insertPicture(svgPicture()), raster: drawn },
		]);
		const zip = await JSZip.loadAsync(bytes);
		zip.file('visio/media/image2.svg', svgPicture('<script/>'));
		const model = await parseVsdx(await zip.generateAsync({ type: 'uint8array' }));
		expect(model.pages[0]?.shapes[0]?.image).toMatchObject({ mimeType: 'image/png', bytes: drawn });
		// The picture is there: nothing says that it was left out.
		const codes = model.diagnostics.map(({ code }) => code);
		expect(codes).toContain('picture-original-ignored');
		expect(codes).not.toContain('unsupported-image');
	});

	it('never draws an SVG that lost its picture over a new one', async () => {
		const { bytes } = await editVsdx(await createVsdx(), [
			{ ...insertPicture(svgPicture()), raster: drawn },
		]);
		const zip = await JSZip.loadAsync(bytes);
		// Another program renumbered the PNG and left the SVG under the next free id.
		const part = 'visio/pages/_rels/page1.xml.rels';
		const rels = await zip.file(part)!.async('string');
		zip.file(part, rels.replace('"rId1Svg"', '"rId2Svg"'));
		const source = await zip.generateAsync({ type: 'uint8array' });
		const next = { ...insertPicture(drawn), shapeId: '2' };
		const plain = await parseVsdx((await editVsdx(source, [next])).bytes);
		expect(plain.pages[0]!.shapes.map(({ image }) => image?.mimeType)).toEqual([
			'image/png',
			'image/png',
		]);
		const svg = await editVsdx(source, [{ ...next, image: svgPicture(), raster: drawn }]);
		expect((await parseVsdx(svg.bytes)).pages[0]!.shapes[1]!.image?.mimeType).toBe('image/svg+xml');
	});

	it('says that an SVG without a drawn PNG is blank in Visio, and refuses other pairs', async () => {
		const drawing = await createVsdx();
		const alone = await editVsdx(drawing, [insertPicture(svgPicture())]);
		expect(alone.diagnostics?.map(({ code }) => code)).toContain('edit-picture-svg-only');
		await expect(
			editVsdx(drawing, [{ ...insertPicture(bmpPicture()), raster: drawn }]),
		).rejects.toMatchObject({ code: 'INVALID_EDIT' });
		await expect(
			editVsdx(drawing, [{ ...insertPicture(svgPicture()), raster: bmpPicture() }]),
		).rejects.toMatchObject({ code: 'INVALID_PICTURE' });
	});

	it.each([
		['a run-length encoded BMP', rleBmpPicture()],
		['the first image of a TIFF with several', multiImageTiff()],
	])('stores %s as a PNG', async (_name, source) => {
		expect(inspectVisioPicture(source)).toMatchObject({ pixelWidth: 2, decode: true });
		const inserted = await editVsdx(await createVsdx(), [insertPicture(source)]);
		const image = (await parseVsdx(inserted.bytes)).pages[0]?.shapes[0]?.image;
		expect(image?.mimeType).toBe('image/png');
		expect(decodePng(image!.bytes)?.rgb).toEqual(Uint8Array.of(255, 0, 0, 0, 255, 0));
	});

	it('takes the PNG out of a BMP file, and refuses one of another size', async () => {
		const inserted = await editVsdx(await createVsdx(), [
			insertPicture(pngBmpPicture(drawn, 4, 2)),
		]);
		const pkg = await VisioPackage.open(inserted.bytes);
		expect(await pkg.readBytes('visio/media/image1.png')).toEqual(drawn);
		await expect(
			editVsdx(await createVsdx(), [insertPicture(pngBmpPicture(drawn, 4, 3))]),
		).rejects.toMatchObject({ code: 'INVALID_PICTURE' });
	});

	it('draws stored BMP and TIFF pictures that only this library decodes', async () => {
		const { bytes } = await editVsdx(await createVsdx(), [insertPicture(bmpPicture())]);
		for (const [source, sourceMimeType] of [
			[rleBmpPicture(), 'image/bmp'],
			[multiImageTiff(), 'image/tiff'],
		] as const) {
			const zip = await JSZip.loadAsync(bytes);
			zip.file('visio/media/image1.bmp', source);
			const model = await parseVsdx(await zip.generateAsync({ type: 'uint8array' }));
			expect(model.pages[0]?.shapes[0]?.image).toMatchObject({
				mimeType: 'image/png',
				sourceMimeType,
				pixelWidth: 2,
			});
		}
	});

	it('reopens an EMF using a brush record outside the previous conversion subset', async () => {
		const source = brushEmf();
		const inserted = await editVsdx(await createVsdx(), [insertPicture(source)]);
		const resized = await editVsdx(inserted.bytes, [
			{ type: 'resize-shape', pageId: '0', shapeId: '1', width: 4, height: 2 },
		]);
		const pkg = await VisioPackage.open(resized.bytes);
		expect(await pkg.readBytes('visio/media/image1.emf')).toEqual(source);
		expect(decode.decode(await pkg.readBytes('visio/pages/page1.xml'))).toContain(
			'ForeignType="EnhMetaFile"',
		);
		const model = await parseVsdx(resized.bytes, { metafileConverter: convertMetafileToSvgTree });
		const foreign = model.pages[0]?.shapes[0]?.foreignVector;
		expect(foreign).toMatchObject({
			width: 4,
			height: 2,
			vector: { width: 100, height: 100 },
		});
		expect(foreign?.vector.items).toContainEqual(
			expect.objectContaining({
				kind: 'path',
				paint: expect.objectContaining({ fill: '#ff0000' }),
			}),
		);
	});

	it.each([
		['SVG script', svgPicture('<script/>')],
		['SVG event handler', svgPicture('<rect onload="void(0)"/>')],
		[
			'SVG external paint',
			svgPicture('<rect fill="url(https://example.test/file.svg#gradient)"/>'),
		],
		['truncated BMP', bmpPicture().slice(0, -1)],
		['truncated TIFF', tiffPicture().slice(0, -1)],
		['truncated EMF', brushEmf().slice(0, -1)],
		['invalid EMF record size', setWord(brushEmf(), 112, 0)],
	])('refuses %s before editing the package', async (_name, image) => {
		await expect(editVsdx(await createVsdx(), [insertPicture(image)])).rejects.toMatchObject({
			code: 'INVALID_PICTURE',
		});
	});
});
