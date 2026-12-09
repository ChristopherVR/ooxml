import { z } from 'zod';
import { createDocx, inspectDocx, setDocxRunText, suggestDocxRunText } from '../docx';
import {
	setDocxContentControlProperties,
	unwrapDocxContentControl,
	wrapDocxContentControl,
} from '../docx-controls';
import { fillDocxFormFields, listDocxFormFields } from '../docx-forms';
import { createTool, editTool, id, index, longText, readTool } from './define';
import type { AutomationTool } from './types';

const format = 'docx';
const extensions = ['.docx'];

const label = z.string().min(1).max(255);
const listItems = z
	.array(z.strictObject({ display: label, value: label.optional() }))
	.min(1)
	.max(1000);

/** Word tools: inspect, create, edit runs directly or as tracked changes, controls, forms. */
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
		name: 'docx_wrap_content_control',
		description:
			'Wrap a passage in a new content control and return its id. inline wraps runs firstRunIndex to lastRunIndex (inclusive) of one paragraph; block wraps body paragraphs paragraphId to lastParagraphId as rich text. Inline controls do not nest: runs already in a control, a hyperlink, a field or a revision are rejected. A checkbox wraps a single ☐ or ☒ character; lists need items; placeholder marks the wrapped text as the prompt Word shows until the user types.',
		format,
		extensions,
		input: {
			level: z.enum(['inline', 'block']),
			paragraphId: id,
			firstRunIndex: index.optional(),
			lastRunIndex: index.optional(),
			lastParagraphId: id.optional(),
			kind: z.enum(['richText', 'text', 'checkbox', 'dropDownList', 'comboBox', 'date']).optional(),
			tag: label.optional(),
			alias: label.optional(),
			lock: z.enum(['sdtLocked', 'contentLocked', 'sdtContentLocked']).optional(),
			placeholder: z.boolean().optional(),
			items: listItems.optional(),
			dateFormat: label.optional(),
		},
		run: (bytes, p) => wrapDocxContentControl(bytes, p),
	}),
	editTool({
		name: 'docx_unwrap_content_control',
		description:
			'Remove a content control of the body and keep its content where it was, with its formatting. id is control:<id> or tag:<tag> from docx_list_form_fields, or the id docx_inspect shows.',
		format,
		extensions,
		input: { id },
		run: (bytes, p) => unwrapDocxContentControl(bytes, p.id),
	}),
	editTool({
		name: 'docx_set_content_control_properties',
		description:
			'Change the tag, title (alias), lock, list items or date format of a content control of the body, named as for docx_unwrap_content_control. An empty tag or alias removes it; lock none unlocks. Items fit only a dropDownList or comboBox, dateFormat only a date.',
		format,
		extensions,
		input: {
			id,
			tag: z.string().max(255).optional(),
			alias: z.string().max(255).optional(),
			lock: z.enum(['none', 'sdtLocked', 'contentLocked', 'sdtContentLocked']).optional(),
			items: listItems.optional(),
			dateFormat: label.optional(),
		},
		run: (bytes, p) => {
			const { id: ref, ...properties } = p;
			return setDocxContentControlProperties(bytes, ref, properties);
		},
	}),
];
