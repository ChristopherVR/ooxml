import JSZip from 'jszip';

const WORD = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/** A reference to one of the notes of `withFootnotes`. */
export const noteReference = (id = 1) => `<w:r><w:footnoteReference w:id="${id}"/></w:r>`;

/** Gives a package of `packProbe` the footnotes 1 to `count`, each of one line. */
export async function withFootnotes(bytes: Uint8Array, count = 1): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(bytes);
	const append = async (name: string, end: string, added: string) => {
		const xml = await zip.file(name)!.async('string');
		if (!xml.includes(end)) throw new Error(`${name} has no ${end}`);
		zip.file(name, xml.replace(end, added + end));
	};
	await append(
		'[Content_Types].xml',
		'</Types>',
		'<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>',
	);
	await append(
		'word/_rels/document.xml.rels',
		'</Relationships>',
		`<Relationship Id="rIdFootnotes" Type="${REL}/footnotes" Target="footnotes.xml"/>`,
	);
	const separator = (id: number, type: string) =>
		`<w:footnote w:type="${type}" w:id="${id}"><w:p><w:r><w:${type}/></w:r></w:p></w:footnote>`;
	const notes = Array.from(
		{ length: count },
		(_, index) =>
			`<w:footnote w:id="${index + 1}"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>note${index + 1}</w:t></w:r></w:p></w:footnote>`,
	);
	zip.file(
		'word/footnotes.xml',
		`<w:footnotes xmlns:w="${WORD}">${separator(-1, 'separator')}${separator(0, 'continuationSeparator')}${notes.join('')}</w:footnotes>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}
