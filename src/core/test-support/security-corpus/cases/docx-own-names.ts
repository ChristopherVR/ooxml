import JSZip from 'jszip';
import { loadDocx } from '../../../docx/parse';
import type { InlineImage, Paragraph } from '../../../docx/model';
import type { SecurityCase } from '../case';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG = 'http://schemas.openxmlformats.org/package/2006/relationships';
const VML = 'urn:schemas-microsoft-com:vml';

// A document whose element and colour names are Object.prototype members, a watermark colour
// of `fill` in the default header and a body paragraph holding `<w:${element}/>`.
function namedDocx(fill: string, element: string): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body><w:p><w:${element}/><w:r><w:t>Kept</w:t></w:r></w:p>` +
			`<w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr></w:body></w:document>`,
	);
	zip.file(
		'word/_rels/document.xml.rels',
		`<Relationships xmlns="${PKG}"><Relationship Id="rId1" Type="${R}/header" Target="header1.xml"/></Relationships>`,
	);
	zip.file(
		'word/header1.xml',
		`<w:hdr xmlns:w="${W}"><w:p><w:r><w:pict><v:shape xmlns:v="${VML}" id="PowerPlusWaterMarkObject1" type="#_x0000_t136" ` +
			`style="position:absolute;width:412pt;height:165pt" fillcolor="${fill}"><v:textpath string="DRAFT"/></v:shape></w:pict></w:r></w:p></w:hdr>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}

async function observe(fill: string, element: string) {
	const { model } = await loadDocx(await namedDocx(fill, element));
	const body = model.blocks[0] as Paragraph;
	const header = model.sections?.[0]?.headers?.default?.blocks[0] as Paragraph | undefined;
	const image = header?.runs.find((run) => run.image?.watermark)?.image as InlineImage | undefined;
	const color = image?.watermark?.color;
	return {
		text: body.runs.map((run) => run.text).join(''),
		color: typeof color === 'string' ? color : typeof color,
	};
}

// Names read from a file were keys into plain object tables, so `constructor` and the other
// Object.prototype members found a function: a watermark fill colour of that name became the
// Object function instead of the default colour an unknown name gets.
export const cases: readonly SecurityCase[] = [
	{
		name: 'a file name that is an Object.prototype member reads like an unknown name',
		limits: { ms: 5_000, heapMb: 256 },
		async run() {
			const unknown = await observe('notAColour', 'notAnElement');
			const prototypeNames = [];
			for (const name of ['constructor', 'toString', 'hasOwnProperty', 'valueOf']) {
				prototypeNames.push(await observe(name, name));
			}
			return { unknown, prototypeNames };
		},
		expected: {
			unknown: { text: 'Kept', color: '#c0c0c0' },
			prototypeNames: Array.from({ length: 4 }, () => ({ text: 'Kept', color: '#c0c0c0' })),
		},
	},
];
