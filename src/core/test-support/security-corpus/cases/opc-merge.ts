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

/** A document that leads to `count` parts, each naming the next one three times. */
function documentWithPartChain(text: string, count: number): Uint8Array {
	const files: Record<string, Uint8Array> = {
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
		'word/_rels/document.xml.rels': relationships('x0.xml'),
	};
	for (let at = 0; at < count; at++) {
		files[`word/x${at}.xml`] = strToU8(`<x>${at}</x>`);
		const next = `x${at + 1}.xml`;
		if (at < count - 1) files[`word/_rels/x${at}.xml.rels`] = relationships(next, next, next);
	}
	return zipSync(files);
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
];
