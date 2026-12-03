import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import type { PdfFontInfo, PdfTextSpan } from '../../pdf/index';
import { convertPdf } from './index';

const font = (bold = false): PdfFontInfo => ({
	name: 'Calibri',
	family: 'Calibri',
	bold,
	italic: false,
	serif: false,
	monospace: false,
});

/** A Calibri 11 span about 5 points a character wide, unless `width` says otherwise. */
export const span = (
	text: string,
	x: number,
	y: number,
	bold = false,
	width = text.length * 5,
): PdfTextSpan => ({
	text,
	x,
	y,
	width,
	fontSize: 11,
	font: font(bold),
	color: '#000000',
	angle: 0,
	rise: 0,
});

export const AREA = { left: 70, right: 520 };
export const PITCH = 13.4;

/** The body paragraphs of a fixture PDF once imported: their XML and their text. */
export async function importedParagraphs(name: string) {
	const bytes = await readFile(new URL(`./__fixtures__/${name}`, import.meta.url));
	const { docx } = await convertPdf(bytes);
	const xml = await (await JSZip.loadAsync(docx)).file('word/document.xml')!.async('string');
	return [...xml.matchAll(/<w:p\b[\s\S]*?<\/w:p>/g)].map((match) => ({
		xml: match[0],
		text: [...match[0].matchAll(/<w:t\b[^>]*>([^<]*)<\/w:t>/g)].map((text) => text[1]).join(''),
	}));
}
