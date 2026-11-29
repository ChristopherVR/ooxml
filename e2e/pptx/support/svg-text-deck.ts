import { readFile, writeFile } from 'node:fs/promises';

import JSZip from 'jszip';

import { fixture } from './deck';

/** The Wingdings check mark as PowerPoint stores `a:sym typeface="Wingdings"` text. */
export const SYM_CHECK = '';

/**
 * The sample deck with its first slide replaced by one 32 pt Georgia text box of two paragraphs:
 * "Done" followed by an `a:sym` Wingdings check mark, and a bulleted paragraph whose arrow bullet
 * is half the text size (`a:buSzPct`), red (`a:buClr`) and Arial (`a:buFont`) while its text is
 * blue. Written to `path`.
 */
export async function writeSvgTextDeck(path: string): Promise<string> {
	const zip = await JSZip.loadAsync(await readFile(fixture('sample-deck.pptx')));
	const symbolRun = `<a:p><a:r><a:rPr sz="3200"><a:latin typeface="Georgia"/><a:sym typeface="Wingdings"/></a:rPr><a:t>Done ${SYM_CHECK}</a:t></a:r></a:p>`;
	const bullet = `<a:p><a:pPr marL="342900" indent="-285750"><a:buClr><a:srgbClr val="FF0000"/></a:buClr><a:buSzPct val="50000"/><a:buFont typeface="Arial"/><a:buChar char="&#8594;"/></a:pPr><a:r><a:rPr sz="3200"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill><a:latin typeface="Georgia"/></a:rPr><a:t>Bulleted</a:t></a:r></a:p>`;
	zip.file(
		'ppt/slides/slide1.xml',
		`<?xml version="1.0" encoding="UTF-8"?><p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Text"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="7315200" cy="4572000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>${symbolRun}${bullet}</p:txBody></p:sp></p:spTree></p:cSld></p:sld>`,
	);
	await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }));
	return path;
}
