// The lists of building blocks added to the glossary part: its paragraphs name lists of the
// glossary's own numbering part, so a list of the document gets a definition there.
import type JSZip from 'jszip';
import { ensureRelationship } from '../opc/index';
import { relationshipsPartFor } from '../opc/relationships';
import { mapStoryBlocks } from './cell-blocks';
import { levelsForCopy } from './list-levels';
import type { Block } from './model';
import { createListDefinition } from './numbering-editing';
import type { NumberingCatalog } from './numbering-model';
import { appendDefinitions } from './numbering-package';
import { parseNumberingCatalog } from './numbering-parse';
import { registerNumberingPart } from './numbering-parts';
import { resolveInternalTarget, storyRelationships } from './package-parts';
import { buildXml, parseXml, WORD_NS } from './xml';

const NUMBERING_RELATIONSHIP =
	'http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering';

/** Whether a paragraph of `blocks` is in a list; zero takes one out of its style's list. */
function hasLists(blocks: Block[]): boolean {
	let found = false;
	mapStoryBlocks(blocks, (paragraph) => {
		found ||= Boolean(paragraph.numbering?.numId);
		return paragraph;
	});
	return found;
}

/**
 * `entries`, the blocks of each added building block, with the numbers of lists of the glossary
 * part `glossaryPart`, whose definitions are written. A list the document does not define is left
 * out: its number could be that of an unrelated list there.
 */
export async function withGlossaryLists(
	zip: JSZip,
	glossaryPart: string,
	entries: Block[][],
	document: NumberingCatalog | undefined,
): Promise<Block[][]> {
	if (!entries.some(hasLists)) return entries;
	const relationshipsPart = relationshipsPartFor(glossaryPart);
	const relationships = storyRelationships(
		await zip.file(relationshipsPart)?.async('string'),
		glossaryPart,
	);
	const related = [...relationships.values()].find(
		({ type, mode }) => mode === 'Internal' && type.endsWith('/numbering'),
	);
	const part = related
		? resolveInternalTarget(related.target)
		: `${glossaryPart.slice(0, glossaryPart.lastIndexOf('/') + 1)}numbering.xml`;
	const xml = (await zip.file(part)?.async('string')) ?? `<w:numbering xmlns:w="${WORD_NS}"/>`;
	const prior = parseNumberingCatalog(xml);
	let next = prior;
	const written = entries.map((blocks) => {
		// Each entry has lists of its own.
		const numIds = new Map<number, number | undefined>();
		return mapStoryBlocks(blocks, (paragraph) => {
			const { numbering, ...rest } = paragraph;
			if (!numbering?.numId) return paragraph;
			if (!numIds.has(numbering.numId)) {
				const list = document && levelsForCopy(document, numbering.numId);
				const made = list && createListDefinition(next, list.levels);
				if (made) next = made.catalog;
				numIds.set(numbering.numId, made?.numId);
			}
			const numId = numIds.get(numbering.numId);
			return numId === undefined ? rest : { ...rest, numbering: { ...numbering, numId } };
		});
	});
	if (next === prior) return written;
	const doc = parseXml(xml);
	appendDefinitions(doc, prior, next);
	zip.file(part, buildXml(doc));
	if (!related) {
		await registerNumberingPart(zip, part);
		await ensureRelationship(zip, relationshipsPart, NUMBERING_RELATIONSHIP, 'numbering.xml');
	}
	return written;
}
