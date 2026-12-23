/**
 * A deck whose font names need quoting, for the bindings that write a style as text (Svelte's
 * `style` attributes, Angular's `[style]` strings): a connector label's typeface and a table
 * style's font, read by the real loader.
 */
import { buildingBlocksContractDeck } from './building-blocks-contract.mjs';

/** A family name a file may hold: it has a comma, a separator and an open bracket in it. */
export const UNUSUAL_FONT = 'A, B;x:(';

const STYLE_ID = '{0C1D2E3F-4A5B-4C6D-8E7F-901234567890}';
const FRAME = '<a:off x="0" y="0"/><a:ext cx="1828800" cy="914400"/>';
const LINE = `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="902" name="Labelled line"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm>${FRAME}</a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="9525"><a:solidFill><a:srgbClr val="123456"/></a:solidFill></a:ln></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1200"><a:latin typeface="${UNUSUAL_FONT}"/></a:rPr><a:t>Label</a:t></a:r></a:p></p:txBody></p:cxnSp>`;
const CELL =
	'<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Cell</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>';
const TABLE = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="903" name="Styled table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm>${FRAME}</p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr><a:tableStyleId>${STYLE_ID}</a:tableStyleId></a:tblPr><a:tblGrid><a:gridCol w="1828800"/></a:tblGrid><a:tr h="914400">${CELL}</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
const STYLES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="${STYLE_ID}"><a:tblStyle styleId="${STYLE_ID}" styleName="Unusual"><a:wholeTbl><a:tcTxStyle><a:font typeface="${UNUSUAL_FONT}"/><a:srgbClr val="224466"/></a:tcTxStyle><a:tcStyle/></a:wholeTbl></a:tblStyle></a:tblStyleLst>`;

/** The connector, the table and the table styles as the loader reads them. */
export async function loadStyleTextDeck(Handler, JSZip) {
	const zip = await JSZip.loadAsync(await buildingBlocksContractDeck(Handler));
	const slidePath = 'ppt/slides/slide1.xml';
	const slide = await zip.file(slidePath).async('string');
	zip.file(
		slidePath,
		slide.replace('</p:spTree>', () => `${LINE}${TABLE}</p:spTree>`),
	);
	zip.file('ppt/tableStyles.xml', STYLES);
	const handler = new Handler();
	try {
		const data = await handler.load(await zip.generateAsync({ type: 'arraybuffer' }));
		const byType = (type) => data.slides[0].elements.find((element) => element.type === type);
		return {
			connector: byType('connector'),
			table: byType('table'),
			tableStyleMap: data.tableStyleMap,
		};
	} finally {
		handler.dispose();
	}
}
