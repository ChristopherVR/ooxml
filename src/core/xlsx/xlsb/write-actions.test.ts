import type JSZip from 'jszip';
import { expect, it } from 'vitest';
import { pictureAnchorAt } from '../index';
import type { FormControlObject, Workbook } from '../model';
import { createWorkbook } from '../workbook';
import type { BinaryPackage } from './source';
import { binaryActions } from './write-actions';

const vml = (macro: string) =>
	'<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel">' +
	'<v:shape id="_x0000_s1025"><x:ClientData ObjectType="Button"><x:Anchor>1, 0, 1, 0, 2, 0, 2, 0</x:Anchor>' +
	`<x:FmlaMacro>${macro}</x:FmlaMacro></x:ClientData></v:shape></xml>`;
const drawing = (macro: string) =>
	'<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">' +
	'<mc:AlternateContent><mc:Choice Requires="a14"><xdr:twoCellAnchor>' +
	`<xdr:sp macro="${macro}"><xdr:nvSpPr><xdr:cNvPr id="1025" name="Button"><a:extLst><a:ext uri="x"><a14:compatExt spid="_x0000_s1025"/></a:ext></a:extLst></xdr:cNvPr></xdr:nvSpPr></xdr:sp>` +
	'</xdr:twoCellAnchor></mc:Choice></mc:AlternateContent></xdr:wsDr>';

/** Saves a button whose copies hold `inVml` and `inDrawing` after `Local` replaced the first. */
async function assign(inVml: string, inDrawing: string): Promise<string[]> {
	const old: FormControlObject = {
		kind: 'formControl',
		controlType: 'button',
		shapeId: 1025,
		anchor: pictureAnchorAt({ row: 1, col: 1 }, 80, 20),
		sourceXml: '',
		vmlOnly: true,
		assignedMacro: null,
		savedMacro: '[1]!A',
	};
	const { savedMacro: _saved, ...rest } = old;
	const book = (button: FormControlObject): Workbook => {
		const workbook = createWorkbook();
		workbook.sheets[0]!.drawings.push(button);
		workbook.vba = { trusted: true } as unknown as NonNullable<Workbook['vba']>;
		return workbook;
	};
	const actions = binaryActions(
		book(old),
		book({ ...rest, assignedMacro: 'Local', assignmentEdited: true }),
		{
			limits: { maxXmlElements: 1000 },
			actions: new Map([[0, { vml: 'a.vml', drawing: 'a.xml' }]]),
		} as unknown as BinaryPackage,
	);
	const parts: Record<string, string> = { 'a.vml': vml(inVml), 'a.xml': drawing(inDrawing) };
	const zip = {
		file: (path: string) => ({ async: async () => new TextEncoder().encode(parts[path]) }),
	} as unknown as JSZip;
	const changed = new Map<string, Uint8Array>();
	await actions.apply(zip, changed);
	return ['a.vml', 'a.xml'].map((path) => new TextDecoder().decode(changed.get(path)));
}

it('replaces an external macro in the VML and the drawing', async () => {
	for (const xml of await assign('[1]!A', '[1]!A')) {
		expect(xml).toContain('Local');
		expect(xml).not.toContain('[1]!A');
	}
});

it.each([
	['[1]!A', '[1]!B'],
	['[1]!B', '[1]!A'],
	['[1]!A', '[0]!Local'],
])('refuses copies that differ: %s and %s', async (inVml, inDrawing) => {
	await expect(assign(inVml, inDrawing)).rejects.toThrow('cannot be preserved');
});
