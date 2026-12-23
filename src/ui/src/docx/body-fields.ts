import type { Node } from 'prosemirror-model';
import type { EditorView } from 'prosemirror-view';
import { closeHistory } from 'prosemirror-history';
import {
	fieldName,
	loadFormulaTableReferences,
	type DocumentModel,
	type DocxLoadLimits,
	type FieldPageLookup,
} from 'ooxml-core/docx';
import {
	fieldPageLookup,
	layoutDocumentModel,
	type LayoutReviewOptions,
} from 'ooxml-core/docx/layout';
import { editorFields, loadWordReferences, type EditorField } from 'ooxml-core/docx/ui';
import { createCanvasMeasurer } from './canvas-measurer';
import { refreshFieldResults } from './field-update';
import type { IncludedFilesHost, WordFieldFileSource } from './included-files';
import type { InsertControllerHost } from './insert-controller';
import { translate, type EditorLocale } from './localization';
import { docToModel } from './model-adapter';
import { blockPageNumbers, refreshTableOfContents } from './toc-commands';

const REFERENCE_FIELDS = new Set(['INDEX', 'TOA', 'BIBLIOGRAPHY', 'CITATION']);

function hasReferences(doc: Node): boolean {
	let found = false;
	const codes: string[] = [];
	doc.descendants((node) => {
		if (found) return false;
		if (node.type.name === 'fieldMarker') {
			const { kind, code } = node.attrs;
			if (kind === 'begin') codes.push('');
			else if (kind === 'code') {
				const last = codes.length - 1;
				const prior = codes[last];
				if (prior !== undefined && prior.length <= 8192) codes[last] = prior + String(code ?? '');
			} else if (kind === 'separate' || kind === 'end') {
				const instruction = kind === 'end' ? codes.pop() : codes.at(-1);
				found = REFERENCE_FIELDS.has(fieldName(instruction ?? ''));
			}
		} else if (node.isInline) {
			found = node.marks.some(
				(mark) =>
					mark.type.name === 'field' && REFERENCE_FIELDS.has(fieldName(String(mark.attrs.instr))),
			);
		}
		return !found;
	});
	return found;
}

/** The pages of `model`, laid out once and only when a field asks for one. */
function lazyPagination(model: () => DocumentModel, options: LayoutReviewOptions) {
	let laid: { numbers: Map<string, string>; lookup: FieldPageLookup } | undefined;
	const get = () => {
		if (laid) return laid;
		const current = model();
		const measurer = createCanvasMeasurer();
		const result = layoutDocumentModel(current, measurer, options);
		return (laid = {
			numbers: blockPageNumbers(current, measurer, result),
			lookup: fieldPageLookup(current, result),
		});
	};
	const pages: FieldPageLookup = {
		get numPages() {
			return get().lookup.numPages;
		},
		at: (id, offset) => get().lookup.at(id, offset),
	};
	return { pageOf: (id: string) => get().numbers.get(id), pages };
}

/**
 * Word's Update Field. Without `fields`, every field of the body (References > Update Fields,
 * Ctrl+A then F9): cross-references, captions, computed fields, page and date fields, tables of
 * contents and figures, indexes, citations and bibliographies. With `fields` (F9 on a selection),
 * only those; then an update that changes nothing says nothing, as Word's does.
 */
export async function updateBodyFields(
	view: EditorView,
	host: Pick<
		InsertControllerHost,
		'view' | 'model' | 'reportError' | 'fileName' | 'userName' | 'clockDefaults'
	> & {
		/** The application's files for INCLUDETEXT and INCLUDEPICTURE; both keep their result without. */
		files?: IncludedFilesHost & {
			source: WordFieldFileSource;
			limits?: DocxLoadLimits | undefined;
		};
	},
	locale: EditorLocale,
	fields?: readonly EditorField[],
): Promise<void> {
	const names = fields && new Set(fields.map((field) => fieldName(field.instr)));
	try {
		const original = view.state.doc;
		const references = names
			? [...names].some((name) => REFERENCE_FIELDS.has(name))
			: hasReferences(original);
		const loaded = references
			? await Promise.all([import('./references/controller'), loadWordReferences()])
			: undefined;
		// A formula's `\#` number picture is formatted by the mail merge's number engine, and
		// its table references read the cells; both load only for a document that needs them.
		const instructions = (fields ?? editorFields(original)).map((field) => field.instr);
		const pictures = instructions.some((instr) => /\\#/.test(instr))
			? await (await import('ooxml-core/docx/mail-merge')).loadNumberPicture()
			: undefined;
		const tables = instructions.some((instr) => instr.trim().startsWith('='))
			? await loadFormulaTableReferences()
			: undefined;
		const { files } = host;
		const included =
			files && instructions.some((instr) => /^\W*(?:INCLUDE|IMPORT)/i.test(instr))
				? await (
						await import('./included-files')
					).loadIncludedFiles(original, fields, files.source, host.model(), locale, files.limits)
				: undefined;
		if (host.view() !== view || original !== view.state.doc || !view.editable) {
			host.reportError(new Error(translate(locale, 'fieldUpdate.changed')));
			return;
		}
		let model = host.model();
		const tr = view.state.tr;
		let checkpoint = tr.doc;
		const readEdits = () => {
			if (checkpoint === tr.doc) return;
			model = docToModel(tr.doc, model, checkpoint);
			checkpoint = tr.doc;
		};
		if (included && files) {
			included.apply(tr, model, files);
			readEdits();
		}
		const clockDefaults = host.clockDefaults?.();
		const clock = { now: new Date(), ...(clockDefaults && { clockDefaults }) };
		const { pageOf, pages } = lazyPagination(() => model, clock);
		const fileName = host.fileName?.();
		const userName = host.userName?.();
		refreshFieldResults(tr, pageOf, false, model, {
			pages,
			...clock,
			...(pictures && { numberPicture: pictures }),
			...(tables && { tableReferences: tables }),
			...(fileName && { fileName }),
			...(userName && { userName }),
			...(fields && {
				ranges: fields.map((field) => {
					const { from, to } = field.result ?? field;
					return { from: tr.mapping.map(from, -1), to: tr.mapping.map(to, 1) };
				}),
			}),
		});
		if (loaded) {
			readEdits();
			const [{ refreshReferences }, references] = loaded;
			refreshReferences(references, tr, model, locale);
		}
		if (!names || names.has('TOC'))
			for (const label of [undefined, 'Figure', 'Table', 'Equation']) {
				readEdits();
				refreshTableOfContents(tr, model, undefined, label);
			}
		if (tr.docChanged) view.dispatch(closeHistory(tr));
		const notice = included?.message();
		if (notice) host.reportError(new Error(notice));
		else if (!tr.docChanged && !fields)
			host.reportError(new Error(translate(locale, 'fieldUpdate.none')));
	} catch (error) {
		host.reportError(error instanceof Error ? error : new Error(String(error)));
	}
}
