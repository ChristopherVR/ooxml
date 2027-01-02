import JSZip from 'jszip';
import { Allowance, carryDrawings } from '../../../docx/carried-drawings';
import { createDocument, loadDocx, saveDocx } from '../../../docx/index';
import type { SecurityCase } from '../case';

const MAIN = 'http://schemas.openxmlformats.org/';
const R = `${MAIN}officeDocument/2006/relationships`;
const A = `${MAIN}drawingml/2006`;
const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';

const WPG = 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup';

const frame = (uri: string, graphic: string) =>
	`<w:p><w:r><w:drawing><wp:inline><wp:extent cx="9" cy="9"/><wp:docPr id="1" name="D"><a:hlinkClick r:id="rFar"/></wp:docPr><a:graphic><a:graphicData uri="${uri}">${graphic}</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
const box = (look: string, attributes = '') =>
	frame(
		WPS,
		`<wps:wsp${attributes}><wps:cNvSpPr/><wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${look}<a:effectLst><a:glow rad="5"><a:srgbClr val="000000"/></a:glow></a:effectLst></wps:spPr><wps:bodyPr/></wps:wsp>`,
	);
/** A group with the chart `rChart`. */
const CHART_GROUP = frame(
	WPG,
	`<wpg:wgp xmlns:wpg="${WPG}"><wpg:cNvGrpSpPr/><wpg:grpSpPr/><wpg:graphicFrame><wpg:cNvPr id="2" name="c"/><wpg:cNvFrPr/><wpg:xfrm><a:off x="0" y="0"/><a:ext cx="9" cy="9"/></wpg:xfrm><a:graphic><a:graphicData uri="${A}/chart"><c:chart xmlns:c="${A}/chart" r:id="rChart"/></a:graphicData></a:graphic></wpg:graphicFrame></wpg:wgp>`,
);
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
			rel('rChart', 'chart', 'charts/c.xml'),
		),
	);
	zip.file('word/charts/_rels/c.xml.rels', rels(rel('rBook', 'package', '../book.xlsx')));
	for (const [name, content] of Object.entries(parts)) zip.file(name, content);
	return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

let serial = 0;
const receive = (file: Uint8Array) =>
	carryDrawings(file, () => `1-1-${++serial}`, loadDocx, new Allowance(true));
const taken = async (file: Uint8Array) => Boolean((await receive(file).catch(() => []))[0]?.file);

const svg = (content: string) => `<svg xmlns="http://www.w3.org/2000/svg">${content}</svg>`;
const withSvg = (picture: string | Uint8Array) =>
	sent([box(fill('r:embed="rSvg"'))], { 'word/media/p.svg': picture });

/** A chart whose workbook has the part `xl/workbook.xml`, and others. */
async function withWorkbook(workbook: string, parts: Record<string, string> = {}) {
	const book = new JSZip();
	book.file('[Content_Types].xml', '<Types/>');
	book.file('xl/workbook.xml', workbook);
	for (const [name, content] of Object.entries(parts)) book.file(name, content);
	return sent([CHART_GROUP], {
		'word/charts/c.xml': `<c:chartSpace xmlns:c="${A}/chart" xmlns:r="${R}"><c:chart><c:plotArea/></c:chart><c:externalData r:id="rBook"/></c:chartSpace>`,
		'word/book.xlsx': await book.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }),
	});
}
const nested = (tag: string, depth: number, content: string) =>
	`<${tag}>`.repeat(depth) + content + `</${tag}>`.repeat(depth);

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
			const found = [];
			for (const drawing of drawings)
				found.push(
					...(await receive(await sent([drawing], { 'word/media/p.svg': svg('<script/>') }))),
				);
			const carried = found.find(Boolean)!;
			const image = carried.withTexts([])!;
			const copy = carried.copy(image, '1-1-99', () => [])!;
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
	{
		// The picture was searched as UTF-8 text, where none of these is what it says.
		name: 'an SVG of a drawing from the clipboard hides no script or address',
		limits: { ms: 4000, heapMb: 256 },
		async run() {
			const far = 'https://tracker.test/p';
			const wide = (text: string) =>
				Uint8Array.from([0xff, 0xfe, ...[...text].flatMap((char) => [char.charCodeAt(0), 0])]);
			const results: boolean[] = [];
			for (const picture of [
				wide(svg('<script/>')),
				svg(`<rect style="fill:&#117;rl(${far}#a)"/>`),
				svg(`<style>rect{fill:\\75 rl(${far}#a)}</style>`),
				svg(`<image><set attributeName="href" to="${far}"/></image>`),
				svg('<rect fill="url(#a)"/>'),
			])
				results.push(await taken(await withSvg(picture)));
			return results;
		},
		expected: [false, false, false, false, true],
	},
	{
		name: 'spaces in an SVG of a drawing from the clipboard are read in linear time',
		limits: { ms: 3000, heapMb: 256 },
		run: async () => taken(await withSvg(svg(`<use href=${' '.repeat(80_000)}"#a"/>`))),
		expected: true,
	},
	{
		name: 'comments in a drawing from the clipboard are not taken out one by one without end',
		limits: { ms: 3000, heapMb: 384 },
		run: async () => taken(await sent([box('<!---->'.repeat(80_000))])),
		expected: false,
	},
	{
		name: 'a file from the clipboard with more than one drawing is not read',
		limits: { ms: 3000, heapMb: 384 },
		run: async () => taken(await sent(Array.from({ length: 6000 }, () => box('')))),
		expected: false,
	},
	{
		name: 'the workbook of a chart from the clipboard is cleared in linear time',
		limits: { ms: 3000, heapMb: 384 },
		async run() {
			const folder = '<AlternateContent><Choice><absPath/></Choice></AlternateContent>';
			return taken(await withWorkbook(`<workbook>${folder.repeat(8000)}</workbook>`));
		},
		// Without the workbook.
		expected: true,
	},
	{
		// Each folder was looked for in all that each of the nested elements holds.
		name: 'a folder in the workbook of a chart is not looked for in every nested element',
		limits: { ms: 3000, heapMb: 384 },
		run: async () =>
			taken(
				await withWorkbook(
					`<workbook>${nested('AlternateContent', 100, '<a/>'.repeat(100_000))}${'<absPath/>'.repeat(8)}</workbook>`,
				),
			),
		expected: true,
	},
	{
		name: 'namespaces in the workbook of a chart from the clipboard are not copied for each element',
		limits: { ms: 3000, heapMb: 384 },
		async run() {
			const many = Array.from({ length: 40_000 }, (_, at) => ` xmlns:n${at}="u"`).join('');
			return taken(
				await withWorkbook(`<workbook xmlns="u"${many}>${'<a/>'.repeat(40_000)}</workbook>`),
			);
		},
		expected: true,
	},
	{
		// Only functions were known to fetch: a program or an address in a reference stayed.
		name: 'the workbook of a chart from the clipboard starts no program and reads no other file',
		limits: { ms: 4000, heapMb: 384 },
		async run() {
			const sheet = (formula: string) =>
				`<worksheet><sheetData><row><c r="A1"><f>${formula}</f><v>7</v></c></row></sheetData></worksheet>`;
			const book = (content = '') => `<workbook><sheets/>${content}</workbook>`;
			const results: (string | undefined)[] = [];
			for (const [workbook, formula] of [
				[book(), "zzapp|'topic'!item"],
				[book(), "1+zzapp&#124;<!-- -->'topic' ! item"],
				[book(), "'https://tracker.test/[a]Sheet1'!A1"],
				[book(), '[1]Sheet1!A1'],
				[book(), '"a|b://c"'],
				[book("<definedNames><definedName name='n'>zzapp|t!i</definedName></definedNames>"), '1'],
				[book('<externalReferences/>'), '1'],
			]) {
				const [got] = await receive(
					await withWorkbook(workbook!, { 'xl/worksheets/sheet1.xml': sheet(formula!) }),
				);
				const zip = await JSZip.loadAsync(got!.file!);
				const [packed] = zip.file(/\.xlsx$/);
				const made = packed && (await JSZip.loadAsync(await packed.async('uint8array')));
				const text = await made?.file('xl/worksheets/sheet1.xml')!.async('string');
				results.push(text && /<c .*<\/c>/.exec(text)![0]);
			}
			return results;
		},
		expected: [
			...Array.from({ length: 4 }, () => '<c r="A1"><v>7</v></c>'),
			'<c r="A1"><f>"a|b://c"</f><v>7</v></c>',
			// The chart comes without the workbook.
			undefined,
			undefined,
		],
	},
	{
		name: 'formulas in the workbook of a chart from the clipboard are read in linear time',
		limits: { ms: 3000, heapMb: 384 },
		async run() {
			const sheet = [`<f>${"[a'".repeat(20_000)}</f>`, '<f x="'.repeat(100_000), '<f>"'.repeat(9)];
			return taken(
				await withWorkbook('<workbook/>', { 'xl/worksheets/sheet1.xml': sheet.join('') }),
			);
		},
		expected: true,
	},
	{
		// Each name was looked up through all the elements around it.
		name: 'a long list of prefixes deep in a drawing from the clipboard is not read',
		limits: { ms: 2000, heapMb: 384 },
		run: async () =>
			taken(
				await sent([
					box(
						`<a:extLst>${nested('a:q', 440, `<a:q Requires="${'a '.repeat(1_900_000)}"/>`)}</a:extLst>`,
					),
				]),
			),
		expected: false,
	},
	{
		// What could not come along was looked for among all that had.
		name: 'pictures that a drawing from the clipboard lacks are left out in linear time',
		limits: { ms: 3000, heapMb: 384 },
		async run() {
			const picture = (id: string) => `<a:w><a:ext uri=""><a:blip r:embed="${id}"/></a:ext></a:w>`;
			const link = (id: string, target: string) =>
				`<Relationship Id="${id}" Type="${R}/image" Target="${target}"/>`;
			const each = (make: (at: number) => string) =>
				Array.from({ length: 9000 }, (_, at) => make(at));
			const links = each((at) => link(`a${at}`, 'media/p.svg') + link(`b${at}`, `${at}.svg`));
			const all = each((at) => picture(`a${at}`) + picture(`b${at}`));
			return taken(
				await sent([box(`<a:extLst>${all.join('')}</a:extLst>`)], {
					'word/media/p.svg': svg('<rect/>'),
					'word/_rels/document.xml.rels': `<Relationships xmlns="${MAIN}package/2006/relationships">${links.join('')}</Relationships>`,
				}),
			);
		},
		expected: false,
	},
];
