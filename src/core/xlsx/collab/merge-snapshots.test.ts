import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { getCell, putCell, deleteCell } from '../cells';
import { loadXlsx } from '../read/load';
import { saveXlsx } from '../write/save';
import { createWorkbook } from '../workbook';
import { mergeWorkbookSnapshots } from './merge-snapshots';

async function branches() {
	const workbook = createWorkbook();
	putCell(workbook.sheets[0]!, 0, 0, { value: 'base A' });
	putCell(workbook.sheets[0]!, 0, 1, { value: 'base B' });
	const base = await saveXlsx(workbook);
	return { base, local: await loadXlsx(base), remote: await loadXlsx(base) };
}

describe('saved workbook merge', () => {
	it('merges independent string edits after each writer regenerates shared-string indexes', async () => {
		const { base, local, remote } = await branches();
		putCell(local.sheets[0]!, 0, 0, { value: 'local A' });
		putCell(remote.sheets[0]!, 0, 1, { value: 'remote B' });
		const result = await mergeWorkbookSnapshots(
			base,
			await saveXlsx(local),
			await saveXlsx(remote),
		);
		expect(result.status).toBe('merged');
		if (result.status !== 'merged') return;
		const book = await loadXlsx(result.bytes);
		expect(getCell(book.sheets[0]!, 0, 0)?.value).toBe('local A');
		expect(getCell(book.sheets[0]!, 0, 1)?.value).toBe('remote B');
	});
	it('combines a value and an independent style change to the same existing cell', async () => {
		const { base, local, remote } = await branches();
		getCell(local.sheets[0]!, 0, 0)!.value = 'new value';
		const style = structuredClone(remote.styles[0]!);
		style.font.bold = true;
		remote.styles.push(style);
		getCell(remote.sheets[0]!, 0, 0)!.styleId = remote.styles.length - 1;
		const result = await mergeWorkbookSnapshots(
			base,
			await saveXlsx(local),
			await saveXlsx(remote),
		);
		expect(result.status).toBe('merged');
		if (result.status !== 'merged') return;
		const book = await loadXlsx(result.bytes),
			cell = getCell(book.sheets[0]!, 0, 0)!;
		expect(cell.value).toBe('new value');
		expect(book.styles[cell.styleId ?? 0]?.font.bold).toBe(true);
	});
	it('preserves independent additions and deletions while refusing same-cell conflicts', async () => {
		const { base, local, remote } = await branches();
		deleteCell(local.sheets[0]!, 0, 0);
		putCell(remote.sheets[0]!, 1, 0, { value: 'added' });
		const result = await mergeWorkbookSnapshots(
			base,
			await saveXlsx(local),
			await saveXlsx(remote),
		);
		expect(result.status).toBe('merged');
		if (result.status !== 'merged') return;
		const book = await loadXlsx(result.bytes);
		expect(getCell(book.sheets[0]!, 0, 0)).toBeUndefined();
		expect(getCell(book.sheets[0]!, 1, 0)?.value).toBe('added');
		getCell(remote.sheets[0]!, 0, 0)!.value = 'edited deleted cell';
		expect(
			(await mergeWorkbookSnapshots(base, await saveXlsx(local), await saveXlsx(remote))).status,
		).toBe('unresolved');
	});
	it.each([
		['Local collaboration', 'Local Excel retained', 'Remote Excel retained'],
		['Budget 2025', 'Budget 2026', 'Forecast 2025'],
		['Approved', 'Rejected', 'Approved by Anna'],
	])('never blends two new values typed over the text cell %s', async (before, mine, theirs) => {
		const { local: initial } = await branches();
		getCell(initial.sheets[0]!, 0, 0)!.value = before;
		const base = await saveXlsx(initial);
		const edited = async (value: string) => {
			const book = await loadXlsx(base);
			putCell(book.sheets[0]!, 0, 0, { value });
			return saveXlsx(book);
		};
		const [a, b] = [await edited(mine), await edited(theirs)];
		for (const result of [
			await mergeWorkbookSnapshots(base, a, b),
			await mergeWorkbookSnapshots(base, b, a),
		]) {
			expect(result.status).toBe('unresolved');
			if (result.status === 'unresolved') expect(result.issues.join()).toContain('/cells/A1');
		}
	});
	it('combines a new text with an independent character format in the same cell', async () => {
		const { local: initial } = await branches();
		putCell(initial.sheets[0]!, 0, 0, {
			value: 'Total due',
			richText: [{ text: 'Total ', font: { bold: true } }, { text: 'due' }],
		});
		const base = await saveXlsx(initial),
			local = await loadXlsx(base),
			remote = await loadXlsx(base);
		const mine = getCell(local.sheets[0]!, 0, 0)!;
		mine.value = 'Total paid';
		mine.richText![1]!.text = 'paid';
		getCell(remote.sheets[0]!, 0, 0)!.richText![0]!.font = { bold: true, italic: true };
		const result = await mergeWorkbookSnapshots(
			base,
			await saveXlsx(local),
			await saveXlsx(remote),
		);
		expect(result.status).toBe('merged');
		if (result.status !== 'merged') return;
		const cell = getCell((await loadXlsx(result.bytes)).sheets[0]!, 0, 0)!;
		expect(cell.value).toBe('Total paid');
		expect(cell.richText?.[0]?.font).toMatchObject({ bold: true, italic: true });
	});
	it('retains unilaterally changed unshared model fields and opaque referenced binary parts', async () => {
		const { base, local, remote } = await branches();
		local.sheets[0]!.pageSetup = { orientation: 'landscape' };
		putCell(remote.sheets[0]!, 0, 1, { value: 'remote' });
		const link = '<Relationship Id="opaque" Type="urn:test" Target="custom/preserved.bin"/>';
		const patch = async (bytes: Uint8Array, value: number) => {
			const zip = await JSZip.loadAsync(bytes);
			zip.file(
				'_rels/.rels',
				(await zip.file('_rels/.rels')!.async('string')).replace(
					'</Relationships>',
					link + '</Relationships>',
				),
			);
			zip.file('custom/preserved.bin', new Uint8Array([value]));
			return zip.generateAsync({ type: 'uint8array' });
		};
		const result = await mergeWorkbookSnapshots(
			await patch(base, 1),
			await patch(await saveXlsx(local), 2),
			await patch(await saveXlsx(remote), 1),
		);
		expect(result.status).toBe('merged');
		if (result.status !== 'merged') return;
		const book = await loadXlsx(result.bytes);
		expect(book.sheets[0]?.pageSetup?.orientation).toBe('landscape');
		expect(
			Array.from(
				await (
					await JSZip.loadAsync(result.bytes)
				)
					.file('custom/preserved.bin')!
					.async('uint8array'),
			),
		).toEqual([2]);
	});
	it.each(['xl/workbook.xml', 'xl/worksheets/sheet1.xml'])(
		'does not silently take one branch for an unmapped source extension change in %s',
		async (path) => {
			const { base, local, remote } = await branches();
			putCell(remote.sheets[0]!, 0, 1, { value: 'remote' });
			const zip = await JSZip.loadAsync(await saveXlsx(local));
			zip.file(
				path,
				(await zip.file(path)!.async('string')).replace(
					/(<\/(?:workbook|worksheet)>)/u,
					'<extLst><ext uri="urn:new"/></extLst>$1',
				),
			);
			const result = await mergeWorkbookSnapshots(
				base,
				await zip.generateAsync({ type: 'uint8array' }),
				await saveXlsx(remote),
			);
			expect(result.status).toBe('unresolved');
			if (result.status === 'unresolved')
				expect(result.issues.join()).toContain('Unmapped source XML');
		},
	);
	it('normalizes independently allocated style ids on different cells', async () => {
		const { base, local, remote } = await branches();
		const bold = structuredClone(local.styles[0]!);
		bold.font.bold = true;
		const italic = structuredClone(remote.styles[0]!);
		italic.font.italic = true;
		local.styles.push(bold);
		remote.styles.push(italic);
		getCell(local.sheets[0]!, 0, 0)!.styleId = 1;
		getCell(remote.sheets[0]!, 0, 1)!.styleId = 1;
		const result = await mergeWorkbookSnapshots(
			base,
			await saveXlsx(local),
			await saveXlsx(remote),
		);
		expect(result.status).toBe('merged');
		if (result.status !== 'merged') return;
		const book = await loadXlsx(result.bytes);
		expect(book.styles[getCell(book.sheets[0]!, 0, 0)?.styleId ?? 0]?.font.bold).toBe(true);
		expect(book.styles[getCell(book.sheets[0]!, 0, 1)?.styleId ?? 0]?.font.italic).toBe(true);
	});
	it('does not treat conflicting formula caches as user edits and preserves unmapped cell metadata', async () => {
		const { local: initial } = await branches();
		putCell(initial.sheets[0]!, 1, 0, { value: 2, formula: '1+1' });
		const base = await saveXlsx(initial),
			local = await loadXlsx(base),
			remote = await loadXlsx(base);
		getCell(local.sheets[0]!, 0, 0)!.value = 'local';
		getCell(remote.sheets[0]!, 0, 1)!.value = 'remote';
		getCell(local.sheets[0]!, 1, 0)!.value = 3;
		getCell(remote.sheets[0]!, 1, 0)!.value = 4;
		const result = await mergeWorkbookSnapshots(
			base,
			await saveXlsx(local),
			await saveXlsx(remote),
		);
		expect(result.status).toBe('merged');
		if (result.status !== 'merged') return;
		const book = await loadXlsx(result.bytes);
		expect(getCell(book.sheets[0]!, 1, 0)?.formula).toBe('1+1');
		expect(book.fullCalcOnLoad).toBe(true);
	});
	it('retains a phonetic guide when another peer formats the same cell', async () => {
		const { local: initial } = await branches();
		getCell(initial.sheets[0]!, 0, 0)!.phonetic = { runs: [{ sb: 0, eb: 1, text: 'reading' }] };
		const base = await saveXlsx(initial),
			local = await loadXlsx(base),
			remote = await loadXlsx(base);
		getCell(local.sheets[0]!, 0, 1)!.value = 'local';
		const bold = structuredClone(remote.styles[0]!);
		bold.font.bold = true;
		remote.styles.push(bold);
		getCell(remote.sheets[0]!, 0, 0)!.styleId = 1;
		const result = await mergeWorkbookSnapshots(
			base,
			await saveXlsx(local),
			await saveXlsx(remote),
		);
		expect(result.status).toBe('merged');
		if (result.status !== 'merged') return;
		expect(getCell((await loadXlsx(result.bytes)).sheets[0]!, 0, 0)?.phonetic?.runs[0]?.text).toBe(
			'reading',
		);
	});
	it('uses remote save stamps while still rejecting conflicting meaningful document properties', async () => {
		const { local: initial } = await branches();
		initial.properties.modified = '2026-01-01T00:00:00Z';
		initial.properties.lastModifiedBy = 'base';
		initial.properties.title = 'baseline title';
		const base = await saveXlsx(initial),
			local = await loadXlsx(base),
			remote = await loadXlsx(base);
		local.properties.modified = '2026-01-02T00:00:00Z';
		local.properties.lastModifiedBy = 'local';
		remote.properties.modified = '2026-01-03T00:00:00Z';
		remote.properties.lastModifiedBy = 'remote';
		getCell(local.sheets[0]!, 0, 0)!.value = 'local';
		getCell(remote.sheets[0]!, 0, 1)!.value = 'remote';
		const result = await mergeWorkbookSnapshots(
			base,
			await saveXlsx(local),
			await saveXlsx(remote),
		);
		expect(result.status).toBe('merged');
		if (result.status !== 'merged') return;
		const book = await loadXlsx(result.bytes);
		expect(book.properties.modified).toBe(remote.properties.modified);
		expect(book.properties.lastModifiedBy).toBe('remote');
		local.properties.title = 'local title';
		remote.properties.title = 'remote title';
		expect(
			(await mergeWorkbookSnapshots(base, await saveXlsx(local), await saveXlsx(remote))).status,
		).toBe('unresolved');
	});

	it('does not raise a conflict when a version only renumbers relationships inside a drawing', async () => {
		const { local: initial } = await branches();
		const baseBytes = await saveXlsx(initial);
		const zip = await JSZip.loadAsync(baseBytes);
		// Attach a minimal drawing with a picture relationship to sheet1.
		const sheet1 = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
		const withR = sheet1.includes('xmlns:r=')
			? sheet1
			: sheet1.replace(
					'<worksheet ',
					'<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ',
				);
		zip.file(
			'xl/worksheets/sheet1.xml',
			withR.replace('</worksheet>', '<drawing r:id="rIdDraw1"/></worksheet>'),
		);
		zip.file(
			'xl/worksheets/_rels/sheet1.xml.rels',
			'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
				'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
				'<Relationship Id="rIdDraw1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>' +
				'</Relationships>',
		);
		const drawingXml = (relId: string) =>
			'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
			'<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
			`<xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>` +
			`<xdr:to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>` +
			`<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Pic"/><xdr:cNvPicPr/></xdr:nvPicPr>` +
			`<xdr:blipFill><a:blip r:embed="${relId}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>` +
			`<xdr:spPr/></xdr:pic><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`;
		const drawingRels = (relId: string) =>
			'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
			'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
			`<Relationship Id="${relId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>` +
			'</Relationships>';
		zip.file('xl/drawings/drawing1.xml', drawingXml('rId1'));
		zip.file('xl/drawings/_rels/drawing1.xml.rels', drawingRels('rId1'));
		zip.file('xl/media/image1.png', new Uint8Array([137, 80, 78, 71]));
		const ct = await zip.file('[Content_Types].xml')!.async('string');
		zip.file(
			'[Content_Types].xml',
			ct.replace(
				'</Types>',
				'<Default Extension="png" ContentType="image/png"/>' +
					'<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>',
			),
		);
		const base = await zip.generateAsync({ type: 'uint8array' });

		// Local renumbers the drawing relationship rId1 -> rId9 without changing the picture.
		const localZip = await JSZip.loadAsync(base);
		localZip.file('xl/drawings/drawing1.xml', drawingXml('rId9'));
		localZip.file('xl/drawings/_rels/drawing1.xml.rels', drawingRels('rId9'));
		const localBytes = await localZip.generateAsync({ type: 'uint8array' });

		// Remote renumbers the drawing relationship rId1 -> rId4 and edits a cell.
		const remoteZip = await JSZip.loadAsync(base);
		remoteZip.file('xl/drawings/drawing1.xml', drawingXml('rId4'));
		remoteZip.file('xl/drawings/_rels/drawing1.xml.rels', drawingRels('rId4'));
		const remoteBytes = await remoteZip.generateAsync({ type: 'uint8array' });

		const result = await mergeWorkbookSnapshots(base, localBytes, remoteBytes);
		expect(result.status).toBe('merged');
	});
});
