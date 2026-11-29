import { readFile, writeFile } from 'node:fs/promises';

import JSZip from 'jszip';

import { fixture } from './deck';

/** PowerPoint's square, box, diamond, arrow and check bullets: Wingdings characters. */
export const WINGDINGS_BULLETS = ['§', 'q', 'v', 'Ø', 'ü'];

/**
 * The sample deck with its first slide replaced by one text box of Wingdings-bulleted paragraphs
 * ("Symbol 1" to "Symbol 5", 32 pt Georgia), written to `path`.
 */
export async function writeSymbolBulletDeck(path: string): Promise<string> {
	const zip = await JSZip.loadAsync(await readFile(fixture('sample-deck.pptx')));
	const paragraphs = WINGDINGS_BULLETS.map(
		(char, index) =>
			`<a:p><a:pPr marL="342900" indent="-285750"><a:buFont typeface="Wingdings"/><a:buChar char="${char}"/></a:pPr><a:r><a:rPr sz="3200"><a:latin typeface="Georgia"/></a:rPr><a:t>Symbol ${index + 1}</a:t></a:r></a:p>`,
	).join('');
	zip.file(
		'ppt/slides/slide1.xml',
		`<?xml version="1.0" encoding="UTF-8"?><p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Symbols"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="7315200" cy="4572000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>${paragraphs}</p:txBody></p:sp></p:spTree></p:cSld></p:sld>`,
	);
	await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }));
	return path;
}
