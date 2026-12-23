// Values that no editor of ours writes in the body of a shared document, but a co-author's may: what
// each is, the type of node it is on, and the attributes.
export const WRONG_VALUES: [name: string, type: string, attrs: Record<string, unknown>][] = [
	['text for a list of tab stops', 'paragraph', { tabStops: 'x' }],
	['an object for the bookmarks', 'paragraph', { bookmarks: { length: 2 } }],
	['anchors that are nothing', 'paragraph', { bookmarkAnchors: [null] }],
	['an alignment that does not exist', 'paragraph', { align: 'sideways' }],
	['a style that is no text', 'paragraph', { style: { toString: 1, valueOf: 1 } }],
	['a spacing that is no number', 'paragraph', { spacingBeforeTwips: 'wide' }],
	['a change without its author', 'paragraph', { markRevision: { kind: 'insert' } }],
	['source markup that does not parse', 'paragraph', { sourceParagraphPropertiesXml: '<w:pPr' }],
	['a number that JSON cannot hold', 'paragraph', { spacingBeforeTwips: 5n }],
	['a list with one', 'paragraph', { tabStops: [{ posTwips: 5n }], permissions: [{ id: 5n }] }],
	['a table look with one', 'table', { tableLook: { firstRow: 5n } }],
	['a page colour that is one', 'doc', { pageColor: 5n }],
	['margins that are no JSON', 'table', { cellMargins: '{' }],
	['a grid of words', 'table', { grid: '["a"]' }],
	['a change from nowhere', 'table', { propertyRevision: { prior: { cells: 3 } } }],
	['borders that are no JSON', 'tableCell', { directBorders: '{', margins: 'null' }],
	['a cell over more rows than there are', 'tableCell', { rowspan: 1e9 }],
	['row properties that are a list', 'tableRow', { properties: [1] }],
	['a page colour that is no colour', 'doc', { pageColor: 'red;' }],
	['a number format that does not exist', 'doc', { footnoteNumFmt: 'runes' }],
];
