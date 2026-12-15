export const ODF = {
	office: 'urn:oasis:names:tc:opendocument:xmlns:office:1.0',
	text: 'urn:oasis:names:tc:opendocument:xmlns:text:1.0',
	style: 'urn:oasis:names:tc:opendocument:xmlns:style:1.0',
	fo: 'urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0',
	svg: 'urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0',
	draw: 'urn:oasis:names:tc:opendocument:xmlns:drawing:1.0',
	presentation: 'urn:oasis:names:tc:opendocument:xmlns:presentation:1.0',
	table: 'urn:oasis:names:tc:opendocument:xmlns:table:1.0',
	xlink: 'http://www.w3.org/1999/xlink',
	dc: 'http://purl.org/dc/elements/1.1/',
	xml: 'http://www.w3.org/XML/1998/namespace',
};

const PX_PER_UNIT: Readonly<Record<string, number>> = {
	in: 96,
	cm: 96 / 2.54,
	mm: 96 / 25.4,
	pt: 96 / 72,
	pc: 16,
	px: 1,
};

export function lengthPx(raw: string | undefined): number | undefined {
	if (raw === '0') return 0;
	const match = /^([+-]?(?:\d+(?:\.\d*)?|\.\d+))(in|cm|mm|pt|pc|px)$/.exec(raw ?? '');
	if (!match) return;
	const px = Number(match[1]) * PX_PER_UNIT[match[2]!]!;
	return Math.abs(px) <= 2112 ? px : undefined;
}
