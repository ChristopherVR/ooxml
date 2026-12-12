import type JSZip from 'jszip';
import {
	parseRelationshipsPart,
	relationshipsPartFor,
	resolvePartPath,
} from '../opc/relationships';
import { inspectPackageSignatures } from '../opc/signature/package';
import { openZip } from '../opc/zip-limits';
import { paragraphText, plainParagraphEditable } from './paragraph-text';
import { parseFormSettingsFromRoot, parseTrackChangesFromRoot } from './settings';
import { patchParagraphText } from './write-comment-text';
import {
	buildXml,
	children,
	elements,
	first,
	getW,
	parseXml,
	WORD_NS,
	type XmlElement,
} from './xml';

const main = 'word/document.xml';

async function embeddedDocument(bytes: Uint8Array) {
	const zip = await openZip(bytes, { label: 'Embedded Word document' });
	const xml = await zip.file(main)?.async('string');
	if (!xml) return;
	const doc = parseXml(xml);
	const body = first(doc.documentElement, 'body');
	if (!body) return;
	return { doc, body, zip, paragraphs: children(body, 'p') };
}

/** Direct body paragraphs in document order. Tables and nested stories retain their positions. */
export async function readOleDocumentParagraphs(bytes: Uint8Array): Promise<string[] | undefined> {
	try {
		return (await embeddedDocument(bytes))?.paragraphs.map(paragraphText);
	} catch {
		return undefined;
	}
}

async function editable(zip: JSZip): Promise<boolean> {
	if ((await inspectPackageSignatures(zip)).hasSignatures) return false;
	const rels = await zip.file(relationshipsPartFor(main))?.async('string');
	const settings = rels
		? parseRelationshipsPart(rels).filter((rel) => rel.type.endsWith('/settings'))
		: [];
	const rel = settings[0];
	if (settings.length > 1 || rel?.mode === 'External') return false;
	const path = rel ? resolvePartPath(main, rel.target) : 'word/settings.xml';
	const xml = await zip.file(path)?.async('string');
	if (!xml) return !rel;
	const root = parseXml(xml).documentElement;
	return (
		!!root &&
		!parseTrackChangesFromRoot(root) &&
		!parseFormSettingsFromRoot(root).protection?.enforced
	);
}

/** A plain-looking paragraph may belong to a field result spanning several paragraphs. */
function insideField(body: XmlElement, target: XmlElement): boolean {
	let depth = 0;
	for (const block of elements(body)) {
		if (block === target) return depth !== 0;
		for (const field of Array.from(block.getElementsByTagNameNS(WORD_NS, 'fldChar'))) {
			const type = getW(field, 'fldCharType');
			if (type === 'begin') depth++;
			if (type === 'end' && --depth < 0) return true;
		}
	}
	return true;
}

/** Edit visible text leaves only. The package keeps the original document
 * kind, project, other stories, run properties and interleaved non-text blocks. */
export async function writeOleDocumentParagraphEdit(
	bytes: Uint8Array,
	paragraphIndex: number,
	text: string,
): Promise<Uint8Array> {
	try {
		if (
			!Number.isInteger(paragraphIndex) ||
			paragraphIndex < 0 ||
			/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ud800-\udfff\ufffe\uffff]/u.test(text)
		)
			return bytes;
		const loaded = await embeddedDocument(bytes);
		if (!loaded) return bytes;
		const { doc, body, zip, paragraphs } = loaded;
		const paragraph = paragraphs[paragraphIndex];
		const next = text.replace(/\r\n?/g, '\n');
		if (
			!paragraph ||
			paragraphText(paragraph) === next ||
			!plainParagraphEditable(paragraph) ||
			insideField(body, paragraph) ||
			!(await editable(zip))
		)
			return bytes;
		patchParagraphText(paragraph, next);
		zip.file(main, buildXml(doc));
		return await zip.generateAsync({
			type: 'uint8array',
			compression: 'DEFLATE',
			compressionOptions: { level: 6 },
		});
	} catch {
		return bytes;
	}
}
