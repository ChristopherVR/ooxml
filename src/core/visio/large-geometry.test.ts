import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { addMaster } from './collab/test-support/masters';
import { createVsdx } from './create-document';
import { parseVsdx } from './index';
import { assertViewableDocument } from './ui/scene-validation';

/** `count` shapes of one master with five sections of a hundred rows, as detailed symbols have. */
async function symbols(count: number): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(await createVsdx());
	const rows = Array.from({ length: 100 }, (_, at) => {
		const [x, y] = [at / 100, at % 2];
		return `<Row T="${at ? 'LineTo' : 'MoveTo'}" IX="${at + 1}"><Cell N="X" V="${x}"/><Cell N="Y" V="${y}"/></Row>`;
	}).join('');
	const sections = [0, 1, 2, 3, 4].map(
		(at) => `<Section N="Geometry" IX="${at}">${rows}</Section>`,
	);
	const size = '<Cell N="Width" V="1"/><Cell N="Height" V="1"/>';
	const shapes = `<Shape ID="5" Type="Shape">${size}${sections.join('')}</Shape>`;
	await addMaster(zip, { id: '2', unique: '{A}', shapes });
	const page = Array.from(
		{ length: count },
		(_, at) =>
			`<Shape ID="${at + 1}" Type="Shape" Master="2"><Cell N="PinX" V="1"/><Cell N="PinY" V="1"/></Shape>`,
	);
	zip.file(
		'visio/pages/page1.xml',
		`<PageContents xmlns="http://schemas.microsoft.com/office/visio/2012/main"><Shapes>${page.join('')}</Shapes></PageContents>`,
	);
	return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}
const limits = { maxRuntimeMs: 120_000 };

it('opens a drawing of more than half a million geometry rows', { timeout: 120_000 }, async () => {
	const document = await parseVsdx(await symbols(1100), { limits });
	expect(document.pages[0]!.shapes.at(-1)!.geometry).toHaveLength(5);
	expect(() => assertViewableDocument(document)).not.toThrow();
});

it('refuses a drawing of more than a million', { timeout: 120_000 }, async () => {
	await expect(parseVsdx(await symbols(2001), { limits })).rejects.toMatchObject({
		code: 'GEOMETRY_LIMIT',
	});
});
