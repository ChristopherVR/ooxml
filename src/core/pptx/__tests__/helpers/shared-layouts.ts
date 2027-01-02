/** A deck whose layouts people share, and ways to change them (`shared-room.ts`). */
import JSZip from 'jszip';

import { PptxHandler } from '../../core/PptxHandler';
import { type person, read } from './shared-room';

/** Four slides on the layouts 1, 2, 4 and 3 of one master. */
export const DECK = 'master-layout-inheritance-fills.pptx';
export const layout = (index: number): string => `ppt/slideLayouts/slideLayout${index}.xml`;
export const OWN = [1, 2, 4, 3].map(layout);

/** The deck with an embedded object on its master, which nobody gets from somebody else. */
export async function withObject(): Promise<Uint8Array<ArrayBuffer>> {
	const zip = await JSZip.loadAsync(read(DECK));
	const types = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
	const change = async (part: string, from: string, to: string) =>
		zip.file(part, (await zip.file(part)!.async('string')).replace(from, to));
	await change(
		'ppt/slideMasters/_rels/slideMaster1.xml.rels',
		'</Relationships>',
		`<Relationship Id="rId91" Type="${types}/oleObject" Target="../embeddings/oleObject1.bin"/></Relationships>`,
	);
	await change(
		'ppt/slideMasters/slideMaster1.xml',
		'</p:spTree>',
		'<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="991" name="Object"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="9" cy="9"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole"><p:oleObj r:id="rId91" progId="Package" imgW="1" imgH="1"><p:embed/></p:oleObj></a:graphicData></a:graphic></p:graphicFrame></p:spTree>',
	);
	await change(
		'[Content_Types].xml',
		'<Override',
		'<Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.oleObject"/><Override',
	);
	zip.file('ppt/embeddings/oleObject1.bin', new Uint8Array(64));
	return Uint8Array.from(await zip.generateAsync({ type: 'uint8array' }));
}

/** Save the deck of `one` with a shape of its master moved. */
export async function editMaster(
	one: Awaited<ReturnType<typeof person>>,
	by: number,
	replacesSharedFile = false,
) {
	const loaded = new PptxHandler();
	const { slideMasters } = await loaded.load(read(DECK).buffer);
	loaded.dispose();
	const [master] = slideMasters!;
	const [first, ...others] = master!.elements!;
	return one.handler.save(one.slides, {
		sharedSession: true,
		replacesSharedFile,
		slideMasters: [{ ...master!, elements: [{ ...first!, x: first!.x + by }, ...others] }],
	});
}
