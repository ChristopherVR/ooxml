import { readFile } from 'node:fs/promises';
import { resolve } from 'node:path';
import { describe, expect, it } from 'vitest';
import { loadDocx } from './index';
import {
	describeParagraphFormatChange,
	describeRunFormatChange,
	describeSectionFormatChange,
	formatChangeText,
} from './format-change-description';

// Word 16's Revisions(i).FormatDescription for the changes saved in each fixture (Track Changes on,
// one COM edit each; see `__fixtures__/property-revisions/generate.ps1`). Word pads a number with
// a second space ("Space After:  18 pt"); the balloons here use one.
const WORD: Record<string, string[]> = {
	'describe-run-format': [
		'Formatted: Font: (Default) Arial, Font color: Red',
		'Formatted: Font: Bold, Italic',
		'Formatted: Font: 14 pt, Bold, Italic',
		'Formatted: Font: 14 pt',
		'Formatted: Double underline, French (France), Expanded by 2 pt, Raised by 3 pt, Highlight',
	],
	'describe-run-style': [
		'Formatted: Strong',
		'Formatted: Border: : (Single solid line, Auto, 0.5 pt Line width)',
		'Formatted: Pattern: Clear (Yellow)',
		'Formatted: Superscript, Small caps',
	],
	'describe-para-format': [
		'Formatted: Centered, Space After: 18 pt',
		'Formatted: Heading 1',
		'Formatted: List Paragraph, Bulleted + Level: 1 + Aligned at: 0.25" + Indent at: 0.5"',
	],
	'describe-section': ['Formatted: Right: 1.5", Width: 11", Height: 8.5"'],
};

describe("formatting change descriptions in Word's wording", () => {
	for (const [name, expected] of Object.entries(WORD))
		it(name, async () => {
			const bytes = await readFile(
				resolve(__dirname, '__fixtures__/property-revisions', `${name}.docx`),
			);
			const { model } = await loadDocx(new Uint8Array(bytes));
			const texts: string[] = [];
			for (const block of model.blocks) {
				if (block.type !== 'paragraph') continue;
				const paragraph = describeParagraphFormatChange(block, model);
				if (paragraph) texts.push(formatChangeText(paragraph));
				for (const run of block.runs) {
					const items = describeRunFormatChange(run, model);
					if (items) texts.push(formatChangeText(items));
				}
			}
			for (const section of model.sections ?? []) {
				const items = describeSectionFormatChange(section);
				if (items) texts.push(formatChangeText(items));
			}
			expect(texts.slice(0, expected.length)).toEqual(expected);
		});
});
