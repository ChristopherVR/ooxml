// A hand-written package with a chart sheet whose chart reads another sheet, for the sheet id tests.
import JSZip from 'jszip';
import { DEFAULT_STYLES, HEAD, R, X, ws } from '../mini-package-fixtures';

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG = 'http://schemas.openxmlformats.org/package/2006/relationships';
const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';

export const CHART =
	`${HEAD}<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart>` +
	'<c:plotArea><c:barChart><c:ser><c:tx><c:strRef><c:f>Data!$B$1</c:f></c:strRef></c:tx>' +
	'<c:cat><c:strRef><c:f>Data!$A$2:$A$5</c:f></c:strRef></c:cat>' +
	'<c:val><c:numRef><c:f>Data!$B$2:$B$5</c:f></c:numRef></c:val>' +
	'</c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>';

const ROWS =
	'<row r="1"><c r="A1" t="inlineStr"><is><t>k</t></is></c><c r="B1" t="inlineStr"><is><t>v</t></is></c></row>' +
	[2, 3, 4, 5]
		.map((r) => `<row r="${r}"><c r="A${r}"><v>${r}</v></c><c r="B${r}"><v>${r * 10}</v></c></row>`)
		.join('');

/**
 * A workbook of the given sheets (name, sheetId) where the sheet named `Chart1` is a chart sheet
 * whose chart reads `source` (a chart part's text); every other sheet is a worksheet with `ROWS`.
 */
export async function chartsheetPackage(
	sheets: { name: string; sheetId: number }[],
	chart = CHART,
): Promise<Uint8Array> {
	const zip = new JSZip();
	const overrides = sheets
		.map((s, i) =>
			s.name === 'Chart1'
				? `<Override PartName="/xl/chartsheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml"/>`
				: `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`,
		)
		.join('');
	zip.file(
		'[Content_Types].xml',
		`${HEAD}<Types xmlns="${CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${overrides}<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/><Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>`,
	);
	zip.file(
		'_rels/.rels',
		`${HEAD}<Relationships xmlns="${PKG}"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
	);
	const book = sheets
		.map(
			(s, i) =>
				`<Relationship Id="rId${i + 1}" Type="${REL}/${s.name === 'Chart1' ? 'chartsheet' : 'worksheet'}" Target="${s.name === 'Chart1' ? 'chartsheets' : 'worksheets'}/sheet${i + 1}.xml"/>`,
		)
		.join('');
	zip.file(
		'xl/_rels/workbook.xml.rels',
		`${HEAD}<Relationships xmlns="${PKG}">${book}<Relationship Id="rIdS" Type="${REL}/styles" Target="styles.xml"/></Relationships>`,
	);
	zip.file(
		'xl/workbook.xml',
		`${HEAD}<workbook xmlns="${X}" xmlns:r="${R}"><sheets>${sheets
			.map((s, i) => `<sheet name="${s.name}" sheetId="${s.sheetId}" r:id="rId${i + 1}"/>`)
			.join('')}</sheets></workbook>`,
	);
	zip.file('xl/styles.xml', DEFAULT_STYLES);
	sheets.forEach((s, i) => {
		if (s.name !== 'Chart1') zip.file(`xl/worksheets/sheet${i + 1}.xml`, ws(ROWS));
		else {
			zip.file(
				`xl/chartsheets/sheet${i + 1}.xml`,
				`${HEAD}<chartsheet xmlns="${X}" xmlns:r="${R}"><sheetViews><sheetView workbookViewId="0"/></sheetViews><drawing r:id="rId1"/></chartsheet>`,
			);
			zip.file(
				`xl/chartsheets/_rels/sheet${i + 1}.xml.rels`,
				`${HEAD}<Relationships xmlns="${PKG}"><Relationship Id="rId1" Type="${REL}/drawing" Target="../drawings/drawing1.xml"/></Relationships>`,
			);
		}
	});
	zip.file(
		'xl/drawings/drawing1.xml',
		`${HEAD}<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="9000000" cy="6000000"/><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="${R}" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>`,
	);
	zip.file(
		'xl/drawings/_rels/drawing1.xml.rels',
		`${HEAD}<Relationships xmlns="${PKG}"><Relationship Id="rId1" Type="${REL}/chart" Target="../charts/chart1.xml"/></Relationships>`,
	);
	zip.file('xl/charts/chart1.xml', chart);
	return zip.generateAsync({ type: 'uint8array' });
}

export const formulas = (xml: string): string[] =>
	[...xml.matchAll(/<c:f>([^<]*)<\/c:f>/g)].map((m) => m[1] ?? '');
export const text = async (bytes: Uint8Array, name: string): Promise<string> =>
	(await (await JSZip.loadAsync(bytes)).file(name)?.async('string')) ?? '';
