/** A slide whose shapes name each other: connectors, an effect, a group, and a shape with a fallback. */
import JSZip from 'jszip';

import { PresentationBuilder } from '../../index';

const EMU = 9525;
const SLIDE = 'ppt/slides/slide1.xml';
export const creationId = (id: number): string => `{00000000-0000-4000-8000-0000000000${10 + id}}`;

const named = (id: number, name: string) =>
	`<p:cNvPr id="${id}" name="${name}"><a:extLst><a:ext uri="{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}"><a16:creationId xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" id="${creationId(id)}"/></a:ext></a:extLst></p:cNvPr>`;
const place = (x: number, y: number, width: number, height: number) =>
	`<a:off x="${x * EMU}" y="${y * EMU}"/><a:ext cx="${width * EMU}" cy="${height * EMU}"/>`;
const box = (id: number, name: string, x: number, y: number) =>
	`<p:sp><p:nvSpPr>${named(id, name)}<p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm>${place(x, y, 100, 50)}</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:p><a:r><a:rPr lang="en-US"/><a:t>${name}</a:t></a:r></a:p></p:txBody></p:sp>`;
const link = (id: number, name: string, from: number, to: number, y: number) =>
	`<p:cxnSp><p:nvCxnSpPr>${named(id, name)}<p:cNvCxnSpPr><a:stCxn id="${from}" idx="3"/><a:endCxn id="${to}" idx="1"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm>${place(110, y, 50, 0)}</a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom></p:spPr></p:cxnSp>`;
const group = (id: number, name: string, members: string) => {
	const frame = place(10, 200, 400, 200);
	const child = frame.replace('a:off', 'a:chOff').replace('a:ext', 'a:chExt');
	return `<p:grpSp><p:nvGrpSpPr>${named(id, name)}<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm>${frame}${child}</a:xfrm></p:grpSpPr>${members}</p:grpSp>`;
};
const withFallback = (id: number, name: string, x: number, y: number) =>
	`<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14">${box(id, name, x, y)}</mc:Choice><mc:Fallback>${box(id, `${name} for old readers`, x, y)}</mc:Fallback></mc:AlternateContent>`;
const appears = (id: number) =>
	`<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst><p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="4" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="5" presetID="1" presetClass="entr" presetSubtype="0" fill="hold" grpId="0" nodeType="clickEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:set><p:cBhvr><p:cTn id="6" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="${id}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst><p:bldLst><p:bldP spid="${id}" grpId="0" animBg="1"/></p:bldLst></p:timing>`;

/** A(2) and B(3) joined by Link(4); group G(5) of GA(6), GB(7) and GLink(8); New(9). */
const TREE =
	box(2, 'A', 10, 10) +
	box(3, 'B', 300, 10) +
	link(4, 'Link', 2, 3, 30) +
	group(5, 'G', box(6, 'GA', 10, 200) + box(7, 'GB', 300, 200) + link(8, 'GLink', 6, 7, 220)) +
	withFallback(9, 'New', 500, 10);

/** The deck, with an effect on the shape with the id `animated`. */
export async function linkedShapesDeck(animated = 2): Promise<Uint8Array<ArrayBuffer>> {
	const { handler, createSlide } = await PresentationBuilder.create();
	const zip = await JSZip.loadAsync(await handler.save([createSlide('Blank').build()]));
	const xml = await zip.file(SLIDE)!.async('string');
	const [head, tail] = [xml.indexOf('<p:spTree>'), xml.indexOf('</p:spTree>')];
	const root =
		'<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>';
	const slide = (xml.slice(0, head) + root + TREE + xml.slice(tail))
		.replace(/<p:timing>.*<\/p:timing>/su, '')
		.replace('</p:sld>', `${appears(animated)}</p:sld>`);
	zip.file(SLIDE, slide);
	return Uint8Array.from(await zip.generateAsync({ type: 'uint8array' }));
}

export interface SavedShape {
	id: string;
	name: string;
	creationId: string;
	/** Left and top, in pixels. */
	at: [number, number];
	/** What a connector is attached to. */
	ends?: [string, string];
}

/** The shapes a saved deck has on a slide, in the order of the file, and the ids its effects name. */
export async function savedShapes(
	saved: Uint8Array,
	part = SLIDE,
): Promise<{ shapes: SavedShape[]; effects: string[]; xml: string }> {
	const xml = await (await JSZip.loadAsync(saved)).file(part)!.async('string');
	const tree = xml.slice(xml.indexOf('</p:nvGrpSpPr>') + 1, xml.indexOf('</p:spTree>'));
	const starts = [...tree.matchAll(/<p:(?:sp|cxnSp|grpSp)>/gu)].map(({ index }) => index);
	const shapes = starts.map((start, index): SavedShape => {
		const shape = tree.slice(start, starts[index + 1]);
		const [, id = '', name = ''] = /<p:cNvPr id="(\d+)" name="([^"]*)"/u.exec(shape) ?? [];
		const [, x, y] = /<a:off x="(-?\d+)" y="(-?\d+)"/u.exec(shape) ?? [];
		const from = /<a:stCxn [^>]*id="(\d+)"/u.exec(shape)?.[1];
		const to = /<a:endCxn [^>]*id="(\d+)"/u.exec(shape)?.[1];
		return {
			id,
			name,
			creationId: /<a16:creationId [^>]*id="([^"]*)"/u.exec(shape)?.[1] ?? '',
			at: [Math.round(Number(x) / EMU), Math.round(Number(y) / EMU)],
			...(from && to ? { ends: [from, to] } : {}),
		};
	});
	const effects = [...xml.matchAll(/ spid="(\d+)"/gu)].map((match) => match[1]!);
	return { shapes, effects, xml };
}
