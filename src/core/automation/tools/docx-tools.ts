import { z } from 'zod';
import { createDocx, inspectDocx, setDocxRunText, suggestDocxRunText } from '../docx';
import {
	setDocxContentControlProperties,
	unwrapDocxContentControl,
	wrapDocxContentControl,
} from '../docx-controls';
import {
	CUSTOM_XML_PART_LIMIT,
	listDocxCustomXmlParts,
	removeDocxCustomXmlPart,
	setDocxCustomXmlPart,
} from '../docx-custom-xml';
import { findDocxText, listDocxFields } from '../docx-find';
import { insertDocxField, removeDocxField } from '../docx-fields';
import { setDocxRunFormat } from '../docx-format';
import { fillDocxFormFields, listDocxFormFields } from '../docx-forms';
import {
	deleteDocxParagraph,
	deleteDocxParagraphs,
	insertDocxParagraph,
	splitDocxRun,
} from '../docx-paragraphs';
import { ST_HighlightColor } from '../../docx/generated/wml-simple-types';
import { acceptDocxRevisions, setDocxTrackChanges } from '../docx-revisions';
import { exportDocxToPdf } from '../docx-pdf';
import { createDocxFromOutline } from '../outline';
import { wordBlocks } from '../outline-input';
import { createTool, editTool, exportTool, id, index, longText, readTool } from './define';
import type { AutomationTool } from './types';

const format = 'docx';
const extensions = ['.docx', '.docm'];
const toggle = z.boolean().nullable().optional();
const rgb = z.string().regex(/^#?[0-9a-fA-F]{6}$/u);

const label = z.string().min(1).max(255);
const listItems = z
	.array(z.strictObject({ display: label, value: label.optional() }))
	.min(1)
	.max(1000);

/**
 * Word tools: inspect, find, create, edit and format runs, paragraphs, controls, fields, forms,
 * custom XML, accept tracked changes or turn Track Changes on and off, and save as PDF.
 */
export const docxTools: readonly AutomationTool[] = [
	readTool({
		name: 'docx_inspect',
		description:
			'Inspect Word blocks (tables, nested tables and text boxes included), headers, footers, footnotes and endnotes: stable paragraph ids, runs, properties and warnings.',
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
	readTool({
		name: 'docx_find_text',
		description:
			"Find text in every story (body, tables, headers, footers, footnotes, endnotes, text boxes; a header or footer several sections share is searched once) as Word's Find does, across run boundaries: case-insensitive unless matchCase, literal unless regex (a JavaScript regular expression). Field results are searched, field codes and deleted tracked text are not. Each match gives its paragraphId, which names its story as docx_inspect lists it and the edit tools take it (wordheader1xml-p0, fn2-p0, txbx5-p0), from (its first character) and to (just after its last) as {runIndex, offset} with offsets in UTF-16 code units of the run's text, its text and up to 40 characters before and after it. A regular expression is bounded: at most 200 characters, at most one unbounded quantifier (*, +, {n,}), no repeated group holding a quantifier or an alternative such as (a+)+ or (a|b)*, no backreference, at most 10,000 choices from quantifiers and alternatives at each position (an unbounded quantifier counts as 1000, so it leaves 10 to the rest); it searches the first 10,000 characters of each paragraph, and clipped counts the paragraphs it searched only in part; it stops after 2 seconds in all, and unsearched counts the paragraphs it did not finish. Returns at most maxResults matches (default 100); total counts every match in the searched text, also those past maxResults.",
		format,
		extensions,
		input: {
			text: id.max(32_767),
			regex: z.boolean().optional(),
			matchCase: z.boolean().optional(),
			maxResults: z.number().int().min(1).max(1000).optional(),
		},
		run: (bytes, { text, ...options }) => findDocxText(bytes, text, options),
	}),
	readTool({
		name: 'docx_list_fields',
		description:
			'List the fields (MERGEFIELD, IF, DATE, form fields...) of every story (body, tables, headers, footers, notes, text boxes) in document order, an outer field before those nested in it: paragraphId (naming its story, as the edit tools take it), runIndex (the run starting the field), fieldInstanceId (the id of the field in a document loaded from these bytes), instruction (a nested field appears as {its instruction}), the text it shows and whether it is a simple field. A field of the body or a table whose result spans blocks (a TOC, a merge field whose result is a table) is listed at its begin marker with endParagraphId, the paragraph of its end marker, the paragraphs of its result joined by line breaks (a long result is truncated: it is read from the 10,000 runs from its begin marker and cut after 10,000 characters). Returns at most maxResults fields (default 1000) and the total.',
		format,
		extensions,
		input: { maxResults: z.number().int().min(1).max(10_000).optional() },
		run: (bytes, p) => listDocxFields(bytes, p),
	}),
	createTool({
		name: 'docx_create',
		description:
			'Create a Word document from plain paragraphs or structured blocks (titles, headings, paragraphs, lists and tables with a repeating header). Give only one of paragraphs and blocks.',
		format,
		extensions: ['.docx'],
		input: { paragraphs: z.array(longText).max(10_000).optional(), blocks: wordBlocks.optional() },
		run: async ({ paragraphs, blocks }) => {
			if (!blocks) return createDocx(paragraphs ?? []);
			if (paragraphs) throw new Error('Give paragraphs or blocks, not both');
			return createDocxFromOutline(blocks);
		},
	}),
	editTool({
		name: 'docx_set_run_text',
		description:
			'Set one ordinary text run, preserving its formatting. The paragraph id may be one of the body, a table cell, a header, footer, footnote, endnote or text box. Fields, images, equations and revisions are rejected.',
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
		name: 'docx_delete_paragraphs',
		description:
			'Delete consecutive blocks of the body from the paragraph paragraphId to lastParagraphId (inclusive), the tables between them included, or consecutive paragraphs of one table cell, and return how many blocks went. The bookmarks they hold move to the start of the paragraph after them (the end of the one before at the end of a story) unless keepBookmarks is false, when they go and a bookmark the deletion would cut is refused. The end of a story or cell, a section end, a field or comment crossing the edge and note references are refused. The ids after them change.',
		format,
		extensions,
		input: {
			paragraphId: id,
			lastParagraphId: id.optional(),
			keepBookmarks: z.boolean().optional(),
		},
		run: (bytes, p) => deleteDocxParagraphs(bytes, p),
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
	editTool({
		name: 'docx_wrap_content_control',
		description:
			'Wrap a passage in a new content control and return its id. inline wraps runs firstRunIndex to lastRunIndex (inclusive) of one paragraph; block wraps body paragraphs paragraphId to lastParagraphId as rich text; row wraps the table row holding paragraphId (a cell paragraph of a body table) as rich text, as the repeated row of a list is; Word reads one row per such control. An inline or block control goes inside the controls the whole passage is in and around those wholly in it, as Word nests them (only a rich text or group control holds others); a passage that cuts a control or lies in a control whose content is locked, or runs in a hyperlink or a revision, are rejected; a field goes in only whole (a simple field, or a complex one from its begin to its end marker in that paragraph) and in a rich text control. A checkbox wraps a single ☐ or ☒ character; lists need items; placeholder marks the wrapped text as the prompt Word shows until the user types.',
		format,
		extensions,
		input: {
			level: z.enum(['inline', 'block', 'row']),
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
	readTool({
		name: 'docx_list_custom_xml_parts',
		description:
			'List the custom XML parts (data an application stores in the document and reads back): each part name, root namespace and element, store id (what data-bound content controls name), schema references and the number of controls bound to it.',
		format,
		extensions,
		input: {},
		run: (bytes) => listDocxCustomXmlParts(bytes),
	}),
	editTool({
		name: 'docx_set_custom_xml_part',
		description:
			'Create or replace a custom XML part, named by the namespace of its root element: the part with that namespace is replaced (its store id and the controls bound to it kept), else a part is added with a new store id. The XML must be well-formed UTF-8 with a namespaced root, without a DTD or entity declarations. Word shows the new values in bound controls when it opens the document.',
		format,
		extensions,
		input: { xml: z.string().min(1).max(CUSTOM_XML_PART_LIMIT) },
		run: (bytes, p) => setDocxCustomXmlPart(bytes, p.xml),
	}),
	editTool({
		name: 'docx_remove_custom_xml_part',
		description:
			'Remove a custom XML part, named by its root namespace or its store id, with its properties part and relationships. A part that content controls are bound to is refused.',
		format,
		extensions,
		input: {
			namespace: z.string().min(1).max(2048).optional(),
			storeId: z.string().min(1).max(64).optional(),
		},
		run: (bytes, p) => removeDocxCustomXmlPart(bytes, p),
	}),
	editTool({
		name: 'docx_set_run_format',
		description:
			'Set or remove direct character formatting on runs runIndex to lastRunIndex (inclusive) of one paragraph, field result runs included: bold, italic, underline (single), caps, smallCaps, highlight (a Word highlight color or none), shading and color (RRGGBB, color also auto), font (the Latin font) and size (points, in half points). A value sets the property, null removes the direct formatting so the run takes it from its styles, a property left out is kept. A document tracking changes is rejected.',
		format,
		extensions,
		input: {
			paragraphId: id,
			runIndex: index,
			lastRunIndex: index.optional(),
			set: z.strictObject({
				bold: toggle,
				italic: toggle,
				underline: toggle,
				caps: toggle,
				smallCaps: toggle,
				highlight: z.enum(ST_HighlightColor).nullable().optional(),
				shading: rgb.nullable().optional(),
				color: z
					.union([rgb, z.literal('auto')])
					.nullable()
					.optional(),
				font: z.string().min(1).max(255).nullable().optional(),
				size: z.number().min(1).max(1638).multipleOf(0.5).nullable().optional(),
			}),
		},
		run: (bytes, p) => setDocxRunFormat(bytes, p),
	}),
	editTool({
		name: 'docx_accept_revisions',
		description:
			"Accept the document's tracked changes, or only those by author, as Word's Accept All Changes does: insertions, deletions, moves, formatting, table and section changes, in the body, headers, footers, notes and text boxes. Returns how many were accepted and how many remain. Track Changes stays on if it was: docx_set_track_changes turns it off.",
		format,
		extensions,
		input: { author: z.string().min(1).max(255).optional() },
		run: (bytes, p) => acceptDocxRevisions(bytes, p),
	}),
	editTool({
		name: 'docx_set_track_changes',
		description:
			'Turn Track Changes on or off for later edits. Edit tools that write directly refuse a document with Track Changes on, since their edits would not be tracked: turn it off first, or keep it on and use docx_suggest_run_text. Tracked changes already in the document stay; docx_accept_revisions resolves them.',
		format,
		extensions,
		input: { enabled: z.boolean() },
		run: (bytes, p) => setDocxTrackChanges(bytes, p.enabled),
	}),
	editTool({
		name: 'docx_insert_field',
		description:
			'Insert a field (MERGEFIELD, IF, DATE...) as a w:fldSimple at a character offset of an ordinary text run, in any story (body, tables, headers, footers, notes, text boxes; every section copy of a shared header or footer): the run is split there and the field takes its formatting, its content controls included. A runIndex equal to the number of runs (offset 0) appends to the end of the paragraph, also an empty one. result is the text shown until Word updates the field (fields saving calculates, such as DATE or IF, show the calculated one); a MERGEFIELD shows «Name» by default. Fields whose result comes from outside the document are refused, under any spelling Word reads (any case, quoted, after a backslash): INCLUDETEXT and INCLUDE, INCLUDEPICTURE and IMPORT, LINK, DDE and DDEAUTO (updating them reads a file, reaches a network path or starts a program), DATABASE, FILESIZE, TEMPLATE, USERNAME, USERINITIALS, USERADDRESS, INFO, RD and PRINT. Runs in fields, hyperlinks, revisions or content controls other than unlocked rich text ones, images and equations are rejected.',
		format,
		extensions,
		input: {
			paragraphId: id,
			runIndex: index,
			offset: index,
			instruction: z.string().min(1).max(4096),
			result: longText.optional(),
		},
		run: (bytes, p) => insertDocxField(bytes, p),
	}),
	editTool({
		name: 'docx_remove_field',
		description:
			"Remove the innermost field holding a run (a marker, its instruction or its result) of one paragraph, in any story, or a field of the body or a table whose result spans blocks, from any of its runs. By default its result stays as plain content with its formatting, its tables and paragraphs included, as Word's Unlink does; keepResult false deletes it too, and the text after a spanning field joins the text before it. Fields in tracked changes, and a spanning field crossing a cell edge or (with keepResult false) a section end, are rejected.",
		format,
		extensions,
		input: { paragraphId: id, runIndex: index, keepResult: z.boolean().optional() },
		run: (bytes, p) => removeDocxField(bytes, p),
	}),
	exportTool({
		name: 'docx_export_pdf',
		description:
			"Save the document as a PDF, as Word's Save as PDF does: Print Layout pages with tracked changes accepted and real text, all pages or from one page to another (1-based, inclusive). Fonts the document embeds are used; other families are measured with estimated metrics and written with a standard PDF font, so line and page breaks can differ from Word's. Returns the report: pages written, fonts substituted, characters no font could write, objects left out, and the layout's approximations.",
		format,
		extensions,
		outputExtension: '.pdf',
		input: {
			pages: z
				.strictObject({ from: z.number().int().min(1), to: z.number().int().min(1) })
				.optional(),
		},
		run: (bytes, p) => exportDocxToPdf(bytes, p),
	}),
];
