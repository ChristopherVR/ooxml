import JSZip from 'jszip';

const WORD = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const DRAWING = 'http://schemas.openxmlformats.org/drawingml/2006';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const EMU_PER_POINT = 12700;
/** From the top of the page to the picture, in points. */
const TOP = 36;

/** Gives a package of `packProbe` a header with a picture that text clears above and below. */
export async function withHeaderPicture(bytes: Uint8Array, heightPt: number): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(bytes);
	const edit = async (name: string, from: string, to: string) => {
		const xml = await zip.file(name)!.async('string');
		if (!xml.includes(from)) throw new Error(`${name} has no ${from}`);
		zip.file(name, xml.replace(from, to));
	};
	await edit(
		'[Content_Types].xml',
		'</Types>',
		'<Default Extension="png" ContentType="image/png"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>',
	);
	await edit(
		'word/_rels/document.xml.rels',
		'</Relationships>',
		`<Relationship Id="rIdHeader" Type="${REL}/header" Target="header1.xml"/></Relationships>`,
	);
	await edit(
		'word/document.xml',
		'<w:sectPr>',
		`<w:sectPr><w:headerReference xmlns:r="${REL}" w:type="default" r:id="rIdHeader"/>`,
	);
	const extent = `cx="2540000" cy="${Math.round(heightPt * EMU_PER_POINT)}"`;
	const offset = (axis: 'H' | 'V', from: string, points: number) =>
		`<wp:position${axis} relativeFrom="${from}"><wp:posOffset>${points * EMU_PER_POINT}</wp:posOffset></wp:position${axis}>`;
	const picture = `<pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="p"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId1"/></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext ${extent}/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>`;
	const anchor = `<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>${offset('H', 'margin', 0)}${offset('V', 'page', TOP)}<wp:extent ${extent}/><wp:wrapTopAndBottom/><wp:docPr id="1" name="p"/><a:graphic><a:graphicData uri="${DRAWING}/picture">${picture}</a:graphicData></a:graphic></wp:anchor>`;
	zip.file(
		'word/header1.xml',
		`<w:hdr xmlns:w="${WORD}" xmlns:r="${REL}" xmlns:wp="${DRAWING}/wordprocessingDrawing" xmlns:a="${DRAWING}/main" xmlns:pic="${DRAWING}/picture"><w:p><w:r><w:drawing>${anchor}</w:drawing></w:r></w:p></w:hdr>`,
	);
	zip.file(
		'word/_rels/header1.xml.rels',
		`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/image" Target="media/a.png"/></Relationships>`,
	);
	zip.file('word/media/a.png', PIXEL, { base64: true });
	return zip.generateAsync({ type: 'uint8array' });
}

const PIXEL =
	'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
