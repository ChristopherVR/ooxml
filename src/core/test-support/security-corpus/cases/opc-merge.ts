import { strToU8, zipSync } from 'fflate';

import { mergeDocxSnapshots } from '../../../docx/merge-snapshots';
import type { SecurityCase } from '../case';

// A merge compares parts it cannot merge with everything they lead to. It followed every way to a
// part, so parts that each name the next one more than once took time doubling with each part.

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';

const relationships = (...targets: string[]) =>
	strToU8(
		`<Relationships xmlns="${PR}">${targets
			.map((target, at) => `<Relationship Id="rId${at}" Type="${R}/custom" Target="${target}"/>`)
			.join('')}</Relationships>`,
	);

function documentWith(text: string, parts: Record<string, Uint8Array>): Uint8Array {
	return zipSync({
		'[Content_Types].xml': strToU8(
			'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
				'<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
				'<Default Extension="xml" ContentType="application/xml"/>' +
				'<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
		),
		'_rels/.rels': strToU8(
			`<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`,
		),
		'word/document.xml': strToU8(
			`<w:document xmlns:w="${W}"><w:body><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:body></w:document>`,
		),
		...parts,
	});
}

/** A document that leads to `count` parts, each naming the next one three times. */
function documentWithPartChain(text: string, count: number): Uint8Array {
	const files: Record<string, Uint8Array> = {
		'word/_rels/document.xml.rels': relationships('x0.xml'),
	};
	for (let at = 0; at < count; at++) {
		files[`word/x${at}.xml`] = strToU8(`<x>${at}</x>`);
		const next = `x${at + 1}.xml`;
		if (at < count - 1) files[`word/_rels/x${at}.xml.rels`] = relationships(next, next, next);
	}
	return documentWith(text, files);
}

export const cases: readonly SecurityCase[] = [
	{
		name: 'a merge reads parts that many ways lead to once each',
		limits: { ms: 3_000, heapMb: 256 },
		async run() {
			const [base, mine, theirs] = ['one two', 'one more two', 'one two three'].map((text) =>
				documentWithPartChain(text, 40),
			);
			return { status: (await mergeDocxSnapshots(base!, mine!, theirs!)).status };
		},
		expected: { status: 'merged' },
	},
	{
		name: 'a merge reads relationships that no text names in linear time',
		// CI runners took 3.4 to 7.4 s; walking the list for each link takes over 30 s.
		limits: { ms: 15_000, heapMb: 512 },
		async run() {
			const count = 12_000;
			const linked = (text: string) =>
				documentWith(text, {
					'word/x.xml': strToU8('<x/>'),
					'word/_rels/document.xml.rels': relationships(
						...Array.from({ length: count }, () => 'x.xml'),
						...Array.from({ length: count }, (_, at) => `${text}${at}`),
					),
				});
			const [base, mine, theirs] = [documentWith('one two', {}), linked('one'), linked('two')];
			return { status: (await mergeDocxSnapshots(base, mine, theirs)).status };
		},
		expected: { status: 'merged' },
	},
	{
		name: 'a merge keeps the styles that text needs in linear time',
		limits: { ms: 6_000, heapMb: 1024 },
		async run() {
			const styles = Array.from(
				{ length: 16_000 },
				(_, at) => `<w:style w:styleId="S${at}"><w:basedOn w:val="S${at + 1}"/></w:style>`,
			).join('');
			const styled = documentWith(
				'one two</w:t></w:r></w:p><w:p><w:pPr><w:pStyle w:val="S0"/></w:pPr><w:r><w:t>x',
				{
					'word/styles.xml': strToU8(`<w:styles xmlns:w="${W}">${styles}</w:styles>`),
					'word/_rels/document.xml.rels': strToU8(
						`<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/styles" Target="styles.xml"/></Relationships>`,
					),
				},
			);
			const [base, mine] = ['one two', 'one more two'].map((text) => documentWith(text, {}));
			return { status: (await mergeDocxSnapshots(base!, mine!, styled)).status };
		},
		expected: { status: 'merged' },
	},
];
