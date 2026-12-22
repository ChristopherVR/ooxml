import JSZip from 'jszip';

import { PresentationBuilder } from '../../core/builders/sdk/PresentationBuilder';

const NOTES_PATH = 'ppt/notesSlides/notesSlide1.xml';

const LINK = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink';

/**
 * Notes as PowerPoint writes them: a red run, a superscript in another language, a slide number
 * field, a bold run, a bulleted paragraph with its own spacing, a link and an empty paragraph.
 */
export const RICH_NOTES_BODY =
	'<a:p><a:r><a:rPr lang="fr-FR" sz="1200"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:rPr><a:t>Red</a:t></a:r>' +
	'<a:r><a:rPr lang="de-DE" baseline="30000"/><a:t>up</a:t></a:r>' +
	'<a:fld type="slidenum" id="{0F9B84EA-7D68-4D60-9CB1-D50884785D1C}"><a:rPr lang="en-US"/><a:t>1</a:t></a:fld></a:p>' +
	'<a:p><a:pPr marL="171450" indent="-171450"><a:spcBef><a:spcPts val="600"/></a:spcBef><a:buFont typeface="Arial"/><a:buChar char="•"/></a:pPr>' +
	'<a:r><a:rPr lang="en-US" b="1"/><a:t>Bold</a:t></a:r><a:r><a:rPr lang="en-US"/><a:t> plain</a:t></a:r></a:p>' +
	'<a:p><a:endParaRPr lang="en-GB"/></a:p>' +
	'<a:p><a:r><a:rPr lang="en-US"><a:hlinkClick r:id="rId9" tooltip="Site"/></a:rPr><a:t>Link</a:t></a:r><a:br><a:rPr lang="en-US"/></a:br><a:r><a:rPr lang="en-US"/><a:t>End</a:t></a:r></a:p>';

/** A one-slide deck whose notes body is `body` (`a:p` markup; `rId9` is a web link). */
export async function notesDeck(body: string = RICH_NOTES_BODY): Promise<ArrayBuffer> {
	const { handler, data, createSlide } = await PresentationBuilder.create();
	const slide = createSlide('Blank').build();
	slide.notes = 'placeholder text';
	data.slides.push(slide);
	const zip = await JSZip.loadAsync(await handler.save(data.slides));
	const xml = await zip.file(NOTES_PATH)!.async('string');
	const filled = xml.replace(/<a:p>(?:(?!<\/a:p>).)*placeholder text.*?<\/a:p>/su, () => body);
	if (filled === xml) {
		throw new Error('The notes body was not found.');
	}
	zip.file(NOTES_PATH, filled);
	const relsPath = 'ppt/notesSlides/_rels/notesSlide1.xml.rels';
	const rels = await zip.file(relsPath)!.async('string');
	zip.file(
		relsPath,
		rels.replace(
			'</Relationships>',
			`<Relationship Id="rId9" Type="${LINK}" Target="https://example.com/" TargetMode="External"/></Relationships>`,
		),
	);
	return zip.generateAsync({ type: 'arraybuffer' });
}

/** The notes body's `a:p` markup of a saved deck, and the notes part's relationships. */
export async function savedNotes(bytes: Uint8Array): Promise<{ body: string; rels: string }> {
	const zip = await JSZip.loadAsync(bytes);
	const xml = await zip.file(NOTES_PATH)!.async('string');
	const body = /type="body".*?<p:txBody>.*?(?<text><a:p>.*)<\/p:txBody>/su.exec(xml)?.groups?.text;
	return {
		// The writer spells empty elements out.
		body: (body ?? '').replace(
			/<(?<tag>a:\w+)(?<attributes>[^<>]*)><\/\k<tag>>/gu,
			'<$<tag>$<attributes>/>',
		),
		rels: await zip.file('ppt/notesSlides/_rels/notesSlide1.xml.rels')!.async('string'),
	};
}
