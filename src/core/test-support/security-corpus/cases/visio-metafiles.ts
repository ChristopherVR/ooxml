import { convertMetafileToSvgTree } from 'emf-converter';
import type { VisioMetafileTreeConverter } from '../../../visio/convert-metafile';
import { emf, polygon16, record } from '../../../visio/emf-admission.test-fixtures';
import { tangle } from '../../../visio/metafile-test-fixtures';
import type { VisioDocument } from '../../../visio/model';
import { parseVsdx } from '../../../visio/parser';
import { fixture, relations, shape } from '../../../visio/test-fixtures';
import { assertViewableDocument } from '../../../visio/ui/scene-validation';
import type { SecurityCase } from '../case';

const metafileConverter = convertMetafileToSvgTree as VisioMetafileTreeConverter;

async function open(metafile: Uint8Array): Promise<VisioDocument> {
	const input = await fixture({
		pages: [
			{
				id: '0',
				contents: `<Shapes>${shape('1', '<ForeignData ForeignType="EnhMetaFile"><Rel r:id="m"/></ForeignData>')}</Shapes>`,
			},
		],
		edit: (zip) => {
			zip.file(
				'visio/pages/_rels/page1.xml.rels',
				relations(
					'<Relationship Id="m" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/1.emf"/>',
				),
			);
			zip.file('visio/media/1.emf', metafile);
		},
	});
	return parseVsdx(input, { metafileConverter });
}

/** A picture that claims to come from a metafile, with `inside` as its artwork. */
function accepts(document: VisioDocument, inside: string): boolean {
	const bytes = new TextEncoder().encode(
		`<svg xmlns="http://www.w3.org/2000/svg" width="4" height="4">${inside}</svg>`,
	);
	document.pages[0]!.shapes[0]!.image = {
		mimeType: 'image/svg+xml',
		sourceMimeType: 'image/x-emf',
		pixelWidth: 4,
		pixelHeight: 4,
		bytes,
	};
	try {
		assertViewableDocument(document);
		return true;
	} catch {
		return false;
	}
}

export const cases: readonly SecurityCase[] = [
	{
		name: 'a metafile with a clip path of very many points does not stop the drawing from opening',
		limits: { ms: 2500, heapMb: 256 },
		async run() {
			const tangled = [record(59), polygon16(tangle(40_000)), record(60), record(67, [1])];
			const model = await open(emf([...tangled, polygon16(tangle(3)), record(22, [0])]));
			return [
				model.pages[0]!.shapes.length,
				model.diagnostics.map(({ code }) => code).filter((code) => code.startsWith('emf-')),
			];
		},
		expected: [1, ['emf-picture-work']],
	},
	{
		name: 'the picture of a metafile holds no address behind an entity, a prefix or a nested SVG',
		limits: { ms: 2500, heapMb: 128 },
		async run() {
			const model = await open(emf([polygon16(tangle(3)), record(22, [0])]));
			const nested = btoa('<svg xmlns="http://www.w3.org/2000/svg"><p/></svg>');
			return [
				'<path d="M0 0" fill="url(#a)"></path>',
				'<path d="M0 0" fill="&#117;rl(http://127.0.0.1/)"></path>',
				'<g xml:base="http://127.0.0.1/"></g>',
				'<g a:onload=""></g>',
				'<g xmlns="http://www.w3.org/1999/xhtml"></g>',
				`<image href="data:image/svg+xml;base64,${nested}"></image>`,
			].map((inside) => accepts(model, inside));
		},
		expected: [true, false, false, false, false, false],
	},
];
