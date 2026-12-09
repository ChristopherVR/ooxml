import { z } from 'zod';
import { createDocx, inspectDocx, setDocxRunText, suggestDocxRunText } from '../docx';
import { fillDocxFormFields, listDocxFormFields } from '../docx-forms';
import { deleteDocxParagraph, insertDocxParagraph, splitDocxRun } from '../docx-paragraphs';
import { createTool, editTool, id, index, longText, readTool } from './define';
import type { AutomationTool } from './types';

const format = 'docx';
const extensions = ['.docx'];

/** Word tools: inspect, create, edit runs directly or as tracked changes, paragraphs, forms. */
export const docxTools: readonly AutomationTool[] = [
	readTool({
		name: 'docx_inspect',
		description: 'Inspect Word blocks, stable paragraph ids, runs, properties and warnings.',
		format,
		extensions,
		input: {},
		run: (bytes) => inspectDocx(bytes),
	}),
	readTool({
		name: 'docx_list_form_fields',
		description:
			'List the form fields (content controls and legacy fields) with their ids, kinds, current values and choices, and any editing restriction.',
		format,
		extensions,
		input: {},
		run: (bytes) => listDocxFormFields(bytes),
	}),
	createTool({
		name: 'docx_create',
		description: 'Create a Word document with one paragraph per string.',
		format,
		extensions,
		input: { paragraphs: z.array(longText).max(10_000).default([]) },
		run: (p) => createDocx(p.paragraphs),
	}),
	editTool({
		name: 'docx_set_run_text',
		description:
			'Set one ordinary text run, preserving its formatting. Fields, images, equations and revisions are rejected.',
		format,
		extensions,
		input: { paragraphId: id, runIndex: index, text: longText },
		run: (bytes, p) => setDocxRunText(bytes, p.paragraphId, p.runIndex, p.text),
	}),
	editTool({
		name: 'docx_suggest_run_text',
		description:
			'Propose new text for ordinary runs as tracked changes (a deletion and an insertion by author) that the user accepts or rejects in Word. Run indexes refer to the document before these suggestions.',
		format,
		extensions,
		input: {
			suggestions: z
				.array(z.strictObject({ paragraphId: id, runIndex: index, text: longText }))
				.min(1)
				.max(1000),
			author: z.string().min(1).max(255).optional(),
		},
		run: (bytes, p) =>
			suggestDocxRunText(bytes, p.suggestions, p.author ? { author: p.author } : {}),
	}),
	editTool({
		name: 'docx_fill_form_fields',
		description:
			'Fill form fields by the ids docx_list_form_fields gives: text, a checkbox boolean, a choice, or a YYYY-MM-DD date. If any value is refused nothing is written, unless partial is true.',
		format,
		extensions,
		input: {
			values: z.record(id, z.union([longText, z.boolean(), z.number().finite()])),
			partial: z.boolean().optional(),
		},
		run: (bytes, p) => fillDocxFormFields(bytes, p.values, p.partial ? { partial: true } : {}),
	}),
	editTool({
		name: 'docx_insert_paragraph',
		description:
			"Insert a paragraph before or after another (in the body or a table cell) and return its id. Like Enter in Word it takes the neighbour's paragraph formatting and block content controls, or the following style its style names; style (an existing paragraph style id or name) gives it that style alone. Paragraph ids are positions: the ids after it change, so inspect again.",
		format,
		extensions,
		input: {
			paragraphId: id,
			position: z.enum(['before', 'after']),
			text: longText.optional(),
			style: z.string().min(1).max(255).optional(),
		},
		run: (bytes, p) => insertDocxParagraph(bytes, p),
	}),
	editTool({
		name: 'docx_delete_paragraph',
		description:
			'Delete a paragraph of the body or a table cell. The last paragraph of a story or cell, a paragraph ending a section, and one holding a field, bookmark or comment that reaches past it or a note reference are refused. The ids after it change.',
		format,
		extensions,
		input: { paragraphId: id },
		run: (bytes, p) => deleteDocxParagraph(bytes, p.paragraphId),
	}),
	editTool({
		name: 'docx_split_run',
		description:
			'Split an ordinary text run in two at a character offset (strictly inside it); both runs keep its formatting, hyperlink and content control, so a passage that starts or ends inside a run can be reached by run index.',
		format,
		extensions,
		input: { paragraphId: id, runIndex: index, offset: index },
		run: (bytes, p) => splitDocxRun(bytes, p),
	}),
];
