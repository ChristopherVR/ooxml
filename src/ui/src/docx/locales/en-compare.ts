/** Word's Compare Documents dialog. */
const labels = [
	'Back',
	'Compare',
	'Compare Documents',
	'Original document',
	'Revised document',
	'Use current document as',
	'Choose two files',
	'Label changes with',
	'Show changes at',
	'Word level',
	'Character level',
	'Comparison settings',
	'Headers and footers',
	'Footnotes and endnotes',
	'Text boxes',
	'Moves',
	'Paragraph formatting',
	'Table formatting',
	'Sections',
	'Existing revisions are accepted in the comparison copy. Both source documents stay unchanged.',
	'Comparing documents…',
	'Choose an unencrypted DOCX file for each document.',
	'Unable to compare these documents. Check that both files are valid DOCX documents.',
	'Download comparison',
	'Body text preview',
	'Skipped or partly compared',
	'Insertions: {i}   Deletions: {d}   Formatting changes: {f}',
] as const;

export const enCompare = Object.fromEntries(labels.map((label) => [label, label])) as {
	[Label in (typeof labels)[number]]: string;
};
