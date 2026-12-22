/**
 * Namespace URIs used across the OOXML part families, so parsers never repeat the literals.
 *
 * - `w`: WordprocessingML main.
 * - `p`: PresentationML main.
 * - `x`: SpreadsheetML main.
 * - `a`: DrawingML main.
 * - `c`: DrawingML chart.
 * - `cx`: Office 2016 extended charts (waterfall, histogram, funnel...; `cx:chartSpace`).
 * - `c14`: Office 2010 chart extensions, including built-in modern chart styles.
 * - `dgm`: DrawingML diagram (SmartArt) main.
 * - `dsp`: Office 2007+ diagram drawing (`dsp`).
 * - `wp`: DrawingML Word drawing (`wp:inline`, `wp:anchor`).
 * - `pic`: DrawingML picture.
 * - `wps`: Word 2010 shapes (`wps`).
 * - `r`: Relationships (`r:id`, `r:embed`).
 * - `mc`: Markup compatibility (`mc:AlternateContent`).
 * - `rels`: OPC relationships part.
 * - `contentTypes`: OPC content types part.
 * - `m`: Office Math.
 * - `cp`: Core properties.
 * - `dc`: Dublin Core elements.
 * - `v`: Legacy VML.
 * - `o`: Office VML extensions.
 * - `w10`: Word VML extensions.
 * - `xdr`: SpreadsheetML drawing (`xdr:wsDr`, cell anchors).
 * - `x14`: SpreadsheetML 2009 extensions (`x14:conditionalFormatting`, `x14:dataBar`).
 * - `xm`: SpreadsheetML extension formulas and ranges (`xm:f`, `xm:sqref`).
 * - `x14ac`: SpreadsheetML 2009 attribute extensions (`x14ac:dyDescent`).
 * - `xr`: SpreadsheetML revision ids (`xr:uid`).
 * - `xr3`: SpreadsheetML revision ids, 2016.
 * - `tc`: Excel threaded comments and persons.
 * - `xv`: Legacy VML Excel client data (`x:ClientData`).
 * - `extendedProperties`: Extended (app) properties.
 * - `dcterms`: Dublin Core terms (`dcterms:created`).
 * - `customProperties`: Custom document properties (`docProps/custom.xml`).
 * - `vt`: Document property variant types (`vt:lpwstr`, `vt:vector`).
 * - `xml`: XML itself (`xml:space`).
 *
 * The notes are up here because bundlers ship the comments inside an object literal.
 */
export const NS = {
	w: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
	p: 'http://schemas.openxmlformats.org/presentationml/2006/main',
	x: 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
	a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
	c: 'http://schemas.openxmlformats.org/drawingml/2006/chart',
	cx: 'http://schemas.microsoft.com/office/drawing/2014/chartex',
	c14: 'http://schemas.microsoft.com/office/drawing/2007/8/2/chart',
	dgm: 'http://schemas.openxmlformats.org/drawingml/2006/diagram',
	dsp: 'http://schemas.microsoft.com/office/drawing/2008/diagram',
	wp: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
	pic: 'http://schemas.openxmlformats.org/drawingml/2006/picture',
	wps: 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape',
	r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
	mc: 'http://schemas.openxmlformats.org/markup-compatibility/2006',
	rels: 'http://schemas.openxmlformats.org/package/2006/relationships',
	contentTypes: 'http://schemas.openxmlformats.org/package/2006/content-types',
	m: 'http://schemas.openxmlformats.org/officeDocument/2006/math',
	cp: 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties',
	dc: 'http://purl.org/dc/elements/1.1/',
	v: 'urn:schemas-microsoft-com:vml',
	o: 'urn:schemas-microsoft-com:office:office',
	w10: 'urn:schemas-microsoft-com:office:word',
	xdr: 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
	x14: 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main',
	xm: 'http://schemas.microsoft.com/office/excel/2006/main',
	x14ac: 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac',
	xr: 'http://schemas.microsoft.com/office/spreadsheetml/2014/revision',
	xr3: 'http://schemas.microsoft.com/office/spreadsheetml/2016/revision3',
	tc: 'http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments',
	xv: 'urn:schemas-microsoft-com:office:excel',
	extendedProperties: 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties',
	dcterms: 'http://purl.org/dc/terms/',
	customProperties: 'http://schemas.openxmlformats.org/officeDocument/2006/custom-properties',
	vt: 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes',
	xml: 'http://www.w3.org/XML/1998/namespace',
} as const;
export type NamespaceKey = keyof typeof NS;
