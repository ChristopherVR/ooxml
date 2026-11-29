import { readFile, writeFile } from 'node:fs/promises';

import JSZip from 'jszip';

import { fixture } from './deck';

const run = (text: string, sz: number, cap = '', kern = '0') =>
	`<a:r><a:rPr lang="en-US" sz="${sz}" kern="${kern}"${cap}><a:latin typeface="Arial"/></a:rPr><a:t xml:space="preserve">${text}</a:t></a:r>`;

const box = (id: number, y: number, runs: string, pPr = '', x = 457200) =>
	`<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Text ${id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="4572000" cy="685800"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0"><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p>${pPr}${runs}</a:p></p:txBody></p:sp>`;

/** Black small caps with a red underline (`a:uFill`), for reading the underline's pixels. */
const underlined = `<a:r><a:rPr lang="en-US" sz="4000" kern="0" cap="small" u="sng"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:uFill><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:uFill><a:latin typeface="Arial"/></a:rPr><a:t>Underlined</a:t></a:r>`;

/** A one-cell table whose run is small caps. */
const table = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="6" name="Table 6"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="457200" y="5029200"/><a:ext cx="5486400" cy="914400"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="5486400"/></a:tblGrid><a:tr h="914400"><a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p>${run('Cell Caps', 4000, ' cap="small"')}</a:p></a:txBody><a:tcPr/></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;

/**
 * The sample deck with its first slide replaced by one-line text boxes in 40 pt Arial: "Small
 * Caps" in `a:rPr/@cap="small"`, and what PowerPoint draws for it in plain runs: "S" at 40 pt,
 * "MALL" at 32 pt, " C" at 40 pt (a space keeps the full size) and "APS" at 32 pt (PowerPoint 16
 * COM `BoundWidth` and its PDF export: a plain 0.8 of the size). Then small caps with a red
 * underline ("Underlined"), with a tab stop ("Tab\tcaps") and in a table cell ("Cell Caps").
 * Written to `path`.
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
		)}${box(4, 3429000, underlined)}${box(
			5,
			4114800,
			run('Tab\tcaps', 4000, ' cap="small"'),
			'<a:pPr><a:tabLst><a:tab pos="2743200" algn="l"/></a:tabLst></a:pPr>',
		)}${table}${box(7, 914400, run('Struck Caps', 4000, ' cap="small" strike="sngStrike"'), '', 7010400)}${box(
			8,
			2743200,
			run('Av ', 4000, ' cap="small"', '1200') + run('To', 4000, ' cap="small"'),
			'',
			7010400,
		)}</p:spTree></p:cSld></p:sld>`,
	);
	await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }));
	return path;
}
