import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import JSZip from 'jszip';
import { parseRelationships, relationshipsPartFor } from '../../../opc/relationships';
import { PptxHandler } from '../../core/PptxHandler';
import type { PptxElement, PptxSlide } from '../../core/types';

const CHARTS = new Uint8Array(
	readFileSync(fileURLToPath(new URL('../fixtures/e2e/chart-data-fidelity.pptx', import.meta.url))),
);

const LOGO =
	'<p:sp><p:nvSpPr><p:cNvPr id="900" name="Logo"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>' +
	'<a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="952500"/></a:xfrm>' +
	'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:sp>';

export const relationshipsOf = async (zip: JSZip, part: string) =>
	parseRelationships(await zip.file(relationshipsPartFor(part))?.async('string'));

/** The chart deck with a shape of its own on every layout, which slides then inherit. */
export async function withLayoutArtwork(): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(CHARTS);
	for (const path of Object.keys(zip.files)) {
		if (!/^ppt\/slideLayouts\/[^/]+\.xml$/u.test(path)) continue;
		const xml = await zip.file(path)!.async('string');
		zip.file(path, xml.replace('</p:spTree>', `${LOGO}</p:spTree>`));
	}
	return zip.generateAsync({ type: 'uint8array' });
}

export async function open(bytes: Uint8Array = CHARTS) {
	const handler = new PptxHandler();
	const data = await handler.load(bytes.slice().buffer as ArrayBuffer);
	const slide = data.slides.find(({ elements }) => elements.some(({ type }) => type === 'chart'))!;
	return { handler, data, slide, layout: slide.layoutPath! };
}

export function pasteInherited(slide: PptxSlide, element: PptxElement, id: string): PptxElement {
	const copy = { ...structuredClone(element), id } as PptxElement;
	delete copy.shapeId;
	slide.elements.push(copy);
	slide.isDirty = true;
	return copy;
}
