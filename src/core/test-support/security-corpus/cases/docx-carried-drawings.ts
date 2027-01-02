import JSZip from 'jszip';
import { carryDrawings } from '../../../docx/carried-drawings';
import { createDocument, loadDocx, saveDocx } from '../../../docx/index';
import type { SecurityCase } from '../case';

const MAIN = 'http://schemas.openxmlformats.org/';
const R = `${MAIN}officeDocument/2006/relationships`;
const A = `${MAIN}drawingml/2006`;
const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';

const box = (look: string, attributes = '') =>
	`<w:p><w:r><w:drawing><wp:inline><wp:extent cx="9" cy="9"/><wp:docPr id="1" name="D"><a:hlinkClick r:id="rFar"/></wp:docPr><a:graphic><a:graphicData uri="${WPS}"><wps:wsp${attributes}><wps:cNvSpPr/><wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${look}<a:effectLst><a:glow rad="5"><a:srgbClr val="000000"/></a:glow></a:effectLst></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
const fill = (attribute: string) => `<a:blipFill><a:blip ${attribute}/><a:stretch/></a:blipFill>`;

/** What a page can put on the clipboard as a copied drawing. */
async function sent(drawings: readonly string[], parts: Record<string, string | Uint8Array> = {}) {
	const zip = new JSZip();
	const rel = (id: string, type: string, target: string, mode = '') =>
		`<Relationship Id="${id}" Type="${R}/${type}" Target="${target}"${mode}/>`;
	const rels = (...entries: string[]) =>
		`<Relationships xmlns="${MAIN}package/2006/relationships">${entries.join('')}</Relationships>`;
	zip.file('_rels/.rels', rels(rel('r1', 'officeDocument', 'word/document.xml')));
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${MAIN}wordprocessingml/2006/main" xmlns:r="${R}" xmlns:a="${A}/main" xmlns:wp="${A}/wordprocessingDrawing" xmlns:wps="${WPS}"><w:body>${drawings.join('')}</w:body></w:document>`,
	);
	zip.file(
		'word/_rels/document.xml.rels',
		rels(
			rel('rFar', 'image', 'https://tracker.test/p.png', ' TargetMode="External"'),
			rel('rSvg', 'image', 'media/p.svg'),
			rel('rObject', 'oleObject', 'embeddings/o.bin'),
			rel('rUp', 'image', '../../../p.png'),
		),
	);
	for (const [name, content] of Object.entries(parts)) zip.file(name, content);
	return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

let serial = 0;
const receive = (file: Uint8Array) => carryDrawings(file, () => `1-1-${++serial}`, loadDocx, true);

export const cases: readonly SecurityCase[] = [
	{
		// Copied drawings bring markup and parts through the clipboard, where any page can write.
		name: 'a drawing from the clipboard brings no address, script, object or macro',
		limits: { ms: 6000, heapMb: 256 },
		async run() {
			const drawings = [
				box(fill('r:embed="rFar"')),
				box(fill('r:link="rFar"')),
				box(fill('r:embed="rSvg"')),
				box(fill('r:embed="rObject"')),
				box(fill('r:embed="rUp"')),
				box('', ' macro="Run"'),
			];
			const svg = '<svg xmlns="http://www.w3.org/2000/svg"><script/></svg>';
			const found = await receive(await sent(drawings, { 'word/media/p.svg': svg }));
			const taken = found.find(Boolean)!;
			const image = taken.withTexts([])!;
			const copy = taken.copy(image, '1-1-99', () => [])!;
			const saved = await saveDocx(
				{
					...createDocument(),
					blocks: [{ type: 'paragraph', id: 'p', runs: [{ text: '', image: copy.image }] }],
				},
				copy.media,
			);
			const zip = await JSZip.loadAsync(saved);
			const all = await Promise.all(Object.values(zip.files).map((each) => each.async('string')));
			return {
				taken: found.map(Boolean),
				glow: all.some((text) => text.includes('<a:glow')),
				traces: all.some((text) => /tracker\.test|hlinkClick|macro=|TargetMode/.test(text)),
			};
		},
		expected: {
			taken: [false, false, false, false, false, true],
			glow: true,
			traces: false,
		},
	},
	{
		name: 'a drawing from the clipboard is not unpacked beyond what a drawing has',
		limits: { ms: 4000, heapMb: 256 },
		async run() {
			const parts = { 'word/media/p.svg': new Uint8Array(60_000_000) };
			const file = await sent([box(fill('r:embed="rSvg"'))], parts);
			return receive(file).then(
				() => 'read',
				() => 'refused',
			);
		},
		expected: 'refused',
	},
];
