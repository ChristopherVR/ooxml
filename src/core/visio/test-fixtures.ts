import JSZip from 'jszip';

export const ns = 'http://schemas.microsoft.com/office/visio/2012/main';
export const relationshipNamespace = 'http://schemas.openxmlformats.org/package/2006/relationships';
export const relationshipType = 'http://schemas.microsoft.com/visio/2010/relationships/';
export const cell = (name: string, value: string | number, formula = '') =>
	`<Cell N="${name}" V="${value}"${formula ? ` F="${formula}"` : ''}/>`;
export const row = (index: number, type: string, cells: string) =>
	`<Row IX="${index}" T="${type}">${cells}</Row>`;
export const section = (name: string, contents: string, index = 0) =>
	`<Section N="${name}" IX="${index}">${contents}</Section>`;
const TEXT_ROW = {
	Character:
		'Font=Calibri Color=0 Style=0 Case=0 Pos=0 FontScale=1 Size=0.16666666666666666 DblUnderline=0 Overline=0 Strikethru=0 DoubleStrikethrough=0 Letterspace=0 ColorTrans=0 AsianFont=0 ComplexScriptFont=0 ComplexScriptSize=-1 LangID=en-US',
	Paragraph:
		'IndFirst=0 IndLeft=0 IndRight=0 SpLine=-1.2 SpBefore=0 SpAfter=0 HorzAlign=0 Bullet=0 BulletStr= BulletFont=0 BulletFontSize=-1 TextPosAfterBullet=0 Flags=0',
};
/** A text row after the first as Visio saves it: with every cell, `values` among them. */
export const textRow = (
	kind: keyof typeof TEXT_ROW,
	index: number,
	values: Readonly<Record<string, string | number>> = {},
) =>
	row(
		index,
		'',
		TEXT_ROW[kind]
			.split(' ')
			.map((item) => item.split('=') as [string, string])
			.map(([name, value]) => cell(name, values[name] ?? value))
			.join(''),
	).replace(' T=""', '');
export const rectangle = section(
	'Geometry',
	row(1, 'RelMoveTo', cell('X', 0) + cell('Y', 0)) +
		row(2, 'RelLineTo', cell('X', 1) + cell('Y', 0)) +
		row(3, 'RelLineTo', cell('X', 1) + cell('Y', 1)) +
		row(4, 'RelLineTo', cell('X', 0) + cell('Y', 1)) +
		row(5, 'RelLineTo', cell('X', 0) + cell('Y', 0)),
);
/** The geometry of a straight line, which Visio saves with every line it draws. */
export const straightLine = (length: number) =>
	section(
		'Geometry',
		cell('NoFill', 1) +
			row(1, 'MoveTo', cell('X', 0) + cell('Y', 0)) +
			row(2, 'LineTo', cell('X', length) + cell('Y', 0)),
	);
export const shape = (id: string, contents = rectangle, attributes = '') =>
	`<Shape ID="${id}" ${attributes}>${contents}</Shape>`;
export const relation = (id: string, type: string, target: string, mode = '') =>
	`<Relationship Id="${id}" Type="${relationshipType}${type}" Target="${target}"${mode ? ` TargetMode="${mode}"` : ''}/>`;
export const relations = (contents: string) =>
	`<Relationships xmlns="${relationshipNamespace}">${contents}</Relationships>`;
export const xml = (root: string, contents: string) =>
	`<${root} xmlns="${ns}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${contents}</${root}>`;
export interface FixturePage {
	id: string;
	contents: string;
	attributes?: string;
	width?: number;
	height?: number;
	pageCells?: string;
}
export async function fixture(
	options: {
		pages?: FixturePage[];
		document?: string;
		/** `attributes` go on the Master element (Name, NameU, Hidden); `sheet` is its PageSheet cells. */
		masters?: { id: string; shapes: string; attributes?: string; sheet?: string }[];
		edit?: (zip: JSZip) => void;
	} = {},
): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/visio/document.xml" ContentType="application/vnd.ms-visio.drawing.main+xml"/></Types>',
	);
	zip.file('_rels/.rels', relations(relation('rId1', 'document', 'visio/document.xml')));
	zip.file('visio/document.xml', xml('VisioDocument', options.document ?? ''));
	zip.file(
		'visio/_rels/document.xml.rels',
		relations(
			relation('rId1', 'pages', 'pages/pages.xml') +
				(options.masters ? relation('rId2', 'masters', 'masters/masters.xml') : ''),
		),
	);
	const pages = options.pages ?? [{ id: '0', contents: `<Shapes>${shape('1')}</Shapes>` }];
	zip.file(
		'visio/pages/pages.xml',
		xml(
			'Pages',
			pages
				.map(
					(page, i) =>
						`<Page ID="${page.id}" Name="Page ${i + 1}" ${page.attributes ?? ''}><PageSheet>${cell('PageWidth', page.width ?? 8.5)}${cell('PageHeight', page.height ?? 11)}${page.pageCells ?? ''}</PageSheet><Rel r:id="rId${i + 1}"/></Page>`,
				)
				.join(''),
		),
	);
	zip.file(
		'visio/pages/_rels/pages.xml.rels',
		relations(pages.map((_, i) => relation(`rId${i + 1}`, 'page', `page${i + 1}.xml`)).join('')),
	);
	pages.forEach((page, i) =>
		zip.file(`visio/pages/page${i + 1}.xml`, xml('PageContents', page.contents)),
	);
	if (options.masters) {
		zip.file(
			'visio/masters/masters.xml',
			xml(
				'Masters',
				options.masters
					.map(
						(master, i) =>
							`<Master ID="${master.id}" ${master.attributes ?? ''}>${master.sheet === undefined ? '' : `<PageSheet>${master.sheet}</PageSheet>`}<Rel r:id="rId${i + 1}"/></Master>`,
					)
					.join(''),
			),
		);
		zip.file(
			'visio/masters/_rels/masters.xml.rels',
			relations(
				options.masters
					.map((_, i) => relation(`rId${i + 1}`, 'master', `master${i + 1}.xml`))
					.join(''),
			),
		);
		options.masters.forEach((master, i) =>
			zip.file(
				`visio/masters/master${i + 1}.xml`,
				xml('MasterContents', `<Shapes>${master.shapes}</Shapes>`),
			),
		);
	}
	options.edit?.(zip);
	return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}
/** The points that the lines of path data run to, and 256 points along each of its Beziers. */
export function pathPoints(path: string): (readonly [number, number])[] {
	const points: (readonly [number, number])[] = [];
	for (const [, letter, rest] of path.matchAll(/([MLC]) ([^A-Z]+)/g)) {
		const v = rest!.trim().split(' ').map(Number) as [
			number,
			number,
			number,
			number,
			number,
			number,
		];
		if (letter !== 'C') {
			points.push([v[0], v[1]]);
			continue;
		}
		const [x, y] = points.at(-1)!;
		for (let i = 1; i < 256; i++) {
			const t = i / 256,
				u = 1 - t;
			const at = (a: number, b: number, c: number, d: number) =>
				u * u * u * a + 3 * u * u * t * b + 3 * u * t * t * c + t * t * t * d;
			points.push([at(x, v[0], v[2], v[4]), at(y, v[1], v[3], v[5])]);
		}
		points.push([v[4], v[5]]);
	}
	return points;
}
