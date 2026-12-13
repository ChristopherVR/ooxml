import { documentParagraphs } from './cell-blocks';
import type { Block, DocumentModel } from './model';
import type { Paragraph } from './model-paragraph';
import { countCharactersWithoutSpaces, wordCountSeparators } from './word-count-spaces';

export interface DocumentStats {
	paragraphs: number;
	tables: number;
	sections: number;
	characters: number;
	charactersWithSpaces: number;
	comments: number;
	revisions: number;
}

/** Text a run shows: field instructions and markers are not text, deleted runs are gone. */
function visibleText(paragraph: Paragraph): string {
	return paragraph.runs
		.filter((run) => !run.fieldCode && !run.fieldChar)
		.filter((run) => run.revision?.kind !== 'delete' && run.revision?.kind !== 'moveFrom')
		.map((run) => run.ruby?.base ?? run.text)
		.join('');
}

function paragraphsOf(blocks: readonly Block[]): Paragraph[] {
	return blocks.flatMap((block) =>
		block.type === 'paragraph'
			? [block]
			: block.rows.flatMap((row) => row.flatMap((cell) => cell.paragraphs)),
	);
}

/** Lone tokens Word's word count leaves out: en dash, em dash and bullet. */
const NOT_A_WORD = /^[\u2013\u2014\u2022]+$/u;
/** East Asian characters, each of which Word counts as one word. */
const EAST_ASIAN = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]/u;

/**
 * Word's word count of `text` (NUMWORDS, Review > Word Count), as Word 16 counts: what stands
 * between Word's separators is a word, punctuation and lone hyphens included, except a lone en dash,
 * em dash or bullet; each East Asian character is a word of its own, and the text around it one
 * word per stretch.
 */
export function countWordsAsWord(text: string): number {
	let words = 0;
	for (const token of text.split(wordCountSeparators)) {
		if (!token || NOT_A_WORD.test(token)) continue;
		let stretch = false;
		for (const char of token)
			if (EAST_ASIAN.test(char)) {
				words += stretch ? 2 : 1;
				stretch = false;
			} else stretch = true;
		if (stretch) words++;
	}
	return words;
}

/**
 * The main document's word and character counts, as NUMWORDS and NUMCHARS show them: the text
 * of the body and its tables as it reads (field results, not codes; deleted text left out),
 * characters without spaces. Headers, footers, notes and text boxes are not counted.
 */
export function fieldStatistics(model: DocumentModel): { words: number; characters: number } {
	const text = documentParagraphs(model.blocks).map(visibleText).join('\n');
	return { words: countWordsAsWord(text), characters: countCharactersWithoutSpaces(text) };
}

/** Facts for the File > Info page: counts of what the model holds, not layout results. */
export function documentStats(model: DocumentModel): DocumentStats {
	const paragraphs = paragraphsOf(model.blocks);
	const text = paragraphs.map(visibleText).join('');
	const revisions = paragraphs.reduce(
		(count, paragraph) =>
			count +
			paragraph.runs.filter((run) => run.revision).length +
			(paragraph.markRevision ? 1 : 0),
		0,
	);
	return {
		paragraphs: paragraphs.length,
		tables: model.blocks.filter((block) => block.type === 'table').length,
		sections: model.sections?.length ?? 1,
		characters: countCharactersWithoutSpaces(text),
		charactersWithSpaces: [...text].length,
		comments: model.comments?.length ?? 0,
		revisions,
	};
}

/**
 * The document as plain text for File > Export: one line per paragraph, table cells separated by
 * tabs. Formatting, pictures and notes are not exported.
 */
export function plainText(model: DocumentModel): string {
	return model.blocks
		.map((block) =>
			block.type === 'paragraph'
				? visibleText(block)
				: block.rows
						.map((row) => row.map((cell) => cell.paragraphs.map(visibleText).join(' ')).join('\t'))
						.join('\n'),
		)
		.join('\n');
}
