import { readFile, writeFile } from 'node:fs/promises';

import JSZip from 'jszip';

import { fixture } from './deck';

const run = (text: string, sz: number, cap = '') =>
	`<a:r><a:rPr lang="en-US" sz="${sz}" kern="0"${cap}><a:latin typeface="Arial"/></a:rPr><a:t xml:space="preserve">${text}</a:t></a:r>`;

const box = (id: number, y: number, runs: string) =>
	`<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Text ${id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="457200" y="${y}"/><a:ext cx="6400800" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0"><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p>${runs}</a:p></p:txBody></p:sp>`;

/**
 * The sample deck with its first slide replaced by two one-line text boxes in 40 pt Arial: "Small
 * Caps" in `a:rPr/@cap="small"`, and what PowerPoint draws for it in plain runs: "S" at 40 pt,
 * "MALL" at 32 pt, " C" at 40 pt (a space keeps the full size) and "APS" at 32 pt (PowerPoint 16
 * COM `BoundWidth` and its PDF export: a plain 0.8 of the size). Written to `path`.
 */
export async function writeSmallCapsDeck(path: string): Promise<string> {
	const zip = await JSZip.loadAsync(await readFile(fixture('sample-deck.pptx')));
	zip.file(
		'ppt/slides/slide1.xml',
		`<?xml version="1.0" encoding="UTF-8"?><p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${box(
			2,
			914400,
			run('Small Caps', 4000, ' cap="small"'),
		)}${box(
			3,
			2743200,
			run('S', 4000) + run('MALL', 3200) + run(' C', 4000) + run('APS', 3200),
		)}</p:spTree></p:cSld></p:sld>`,
	);
	await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }));
	return path;
}
