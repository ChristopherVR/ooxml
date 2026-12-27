import { readVisioEmbeddedObject } from '../../../visio/ole-object';
import { convertMetafile } from 'emf-converter';
import { emf, polygon16 } from '../../../visio/emf-admission.test-fixtures';
import { parseVsdx } from '../../../visio/parser';
import { fixture, relations, shape } from '../../../visio/test-fixtures';
import type { SecurityCase } from '../case';

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

/** A page with one embedded object: `target` from the page, declared as `contentType`. */
const drawing = (
	target: string,
	contentType: string,
	bytes: Uint8Array,
	rel = 'package',
	mode = '',
	/** An EMF saved as the object's preview. */
	preview?: Uint8Array,
) =>
	fixture({
		pages: [
			{
				id: '0',
				contents: `<Shapes>${shape(
					'1',
					'<Cell N="PinX" V="1"/><Cell N="PinY" V="1"/><Cell N="Width" V="1"/><Cell N="Height" V="1"/><ForeignData ForeignType="Object" ObjectType="33280"><Rel r:id="rId9"/></ForeignData>',
					'Type="Foreign"',
				)}</Shapes>`,
			},
		],
		edit: (zip) => {
			zip.file(
				'[Content_Types].xml',
				`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/visio/document.xml" ContentType="application/vnd.ms-visio.drawing.main+xml"/>${mode ? '' : `<Override PartName="/${target}" ContentType="${contentType}"/>`}</Types>`,
			);
			zip.file(
				'visio/pages/_rels/page1.xml.rels',
				relations(
					`<Relationship Id="rId9" Type="${R}/${rel}" Target="${mode ? target : `../${target.slice(6)}`}"${mode ? ` TargetMode="${mode}"` : ''}/>`,
				),
			);
			if (!mode) zip.file(target, bytes);
			if (!preview) return;
			zip.file('visio/media/preview.emf', preview);
			zip.file(
				`visio/embeddings/_rels/${target.slice(17)}.rels`,
				relations(`<Relationship Id="rId1" Type="${R}/image" Target="../media/preview.emf"/>`),
			);
		},
	});

const refusal = async (run: () => Promise<unknown>) => {
	try {
		await run();
		return 'accepted';
	} catch (error) {
		return error instanceof Error && 'code' in error ? [error.code, error.message] : 'unexpected';
	}
};

export const cases: readonly SecurityCase[] = [
	{
		name: 'an embedded object that is not an Office package is never handed out to open',
		limits: { ms: 3000, heapMb: 64 },
		run: async () => {
			// An executable header behind a Word content type and a .docx name.
			const bytes = await drawing(
				'visio/embeddings/Report.docx',
				DOCX,
				new Uint8Array([0x4d, 0x5a, 0x90, 0, 3, 0, 0, 0]),
			);
			return refusal(() => readVisioEmbeddedObject(bytes, 'visio/embeddings/Report.docx'));
		},
		expected: ['EDIT_TARGET_NOT_FOUND', 'The embedded document is not a valid Office package.'],
	},
	{
		name: 'a malformed binary OLE container is kept inert and never opened',
		limits: { ms: 3000, heapMb: 64 },
		run: async () => {
			const bytes = await drawing(
				'visio/embeddings/oleObject1.bin',
				'application/vnd.openxmlformats-officedocument.oleObject',
				new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0xff, 0xff]),
				'oleObject',
			);
			const model = await parseVsdx(bytes);
			const object = model.pages[0]?.shapes[0]?.oleObject;
			return [
				object?.format,
				Boolean(object?.refusal),
				await refusal(() => readVisioEmbeddedObject(bytes, 'visio/embeddings/oleObject1.bin')),
			];
		},
		expected: [
			'ole',
			true,
			[
				'EDIT_TARGET_NOT_FOUND',
				'This object is stored for the program that created it; it is shown from its saved picture and kept as it is, but cannot be opened here.',
			],
		],
	},
	{
		name: 'one figure of a preview cannot outlast the time a drawing has to open',
		limits: { ms: 4000, heapMb: 128 },
		run: async () => {
			// The converter fills it in time that grows with the square of its crossing points.
			let seed = 7;
			const next = () => (seed = (seed * 1103515245 + 12345) & 0x7fffffff) % 100;
			const tangle = Array.from({ length: 16_000 }, (): [number, number] => [next(), next()]);
			const bytes = await drawing(
				'visio/embeddings/oleObject1.bin',
				'application/vnd.openxmlformats-officedocument.oleObject',
				new Uint8Array([1, 2, 3, 4]),
				'oleObject',
				'',
				emf([polygon16(tangle)]),
			);
			const metafileConverter = Object.assign(async () => null, {
				toPng: async (data: Uint8Array, options: object) =>
					(await convertMetafile(data, { ...options, format: 'png' }))?.data ?? null,
			});
			const model = await parseVsdx(bytes, { metafileConverter });
			const shape = model.pages[0]?.shapes[0];
			// Drawn or left out, depending on the computer.
			return [shape?.oleObject?.format, (shape?.image?.mimeType ?? 'image/png') === 'image/png'];
		},
		expected: ['ole', true],
	},
	{
		name: 'a linked OLE object is never loaded',
		limits: { ms: 3000, heapMb: 64 },
		run: async () => {
			const bytes = await drawing(
				'https://example.test/a.docx',
				DOCX,
				new Uint8Array(),
				'package',
				'External',
			);
			const model = await parseVsdx(bytes);
			return [
				model.pages[0]?.shapes[0]?.oleObject ?? null,
				model.diagnostics.some((note) => note.code === 'ole-object-linked'),
			];
		},
		expected: [null, true],
	},
];
