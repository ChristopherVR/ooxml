// The fields that show another file: INCLUDETEXT and INCLUDEPICTURE (ECMA-376 Part 1,
// 17.16.5) and their older names INCLUDE and IMPORT. This module only reads the instruction
// and turns a document that is already loaded into content for another one. It opens nothing: an
// application that wants these fields updated supplies the files (`WordFieldFileSource`).
import { fieldTokens } from './field-instruction';
import { cellSourceBlocks, documentParagraphs } from './cell-blocks';
import type { Block, DocumentModel, Paragraph, Table, TextRun } from './model';

/** What an INCLUDETEXT or INCLUDEPICTURE instruction asks for. */
export interface IncludeField {
	kind: 'text' | 'picture';
	/** The file as the field names it: a path or an address, never checked or opened here. */
	file: string;
	/** INCLUDETEXT: only the content of this bookmark. */
	bookmark?: string;
	/** `\* MERGEFORMAT`: a new picture keeps the size of the one it replaces. */
	keepFormat?: true;
}

const KINDS: Readonly<Record<string, IncludeField['kind']>> = {
	INCLUDETEXT: 'text',
	INCLUDE: 'text',
	INCLUDEPICTURE: 'picture',
	IMPORT: 'picture',
};

/** The longest file name accepted; longer than any path Windows or a web server takes. */
const MAX_FILE_NAME = 4096;

/**
 * Reads an INCLUDETEXT or INCLUDEPICTURE instruction; undefined for another field and for the
 * switches this package does not follow (INCLUDETEXT's XML ones: `\n`, `\t` and `\x`).
 */
export function includeField(instr: string): IncludeField | undefined {
	const [name, ...rest] = fieldTokens(instr);
	const type = name?.kind === 'text' ? name.value.toUpperCase() : '';
	const kind = Object.hasOwn(KINDS, type) ? KINDS[type]! : undefined;
	if (!kind) return undefined;
	const args: string[] = [];
	let keepFormat = false;
	for (let at = 0; at < rest.length; at++) {
		const token = rest[at]!;
		if (token.kind === 'text') {
			args.push(token.value);
			continue;
		}
		// `\c` names a converter, which the content of the file decides here.
		if (token.value === '*' || token.value === 'c') {
			const value = rest[++at];
			if (value?.kind !== 'text') return undefined;
			if (token.value === '*' && value.value.toLowerCase() === 'mergeformat') keepFormat = true;
			continue;
		}
		if (!(kind === 'text' ? ['!'] : ['d', 'x', 'y']).includes(token.value)) return undefined;
	}
	const [file, bookmark] = args;
	if (!file?.trim() || file.length > MAX_FILE_NAME || args.length > (kind === 'text' ? 2 : 1))
		return undefined;
	return {
		kind,
		file,
		...(bookmark && { bookmark }),
		...(keepFormat && { keepFormat }),
	};
}

/** What an included document had that its content here does not show. */
export type IncludeLoss = 'objects' | 'notes' | 'lists' | 'styles' | 'links';

/** The most paragraphs and runs one INCLUDETEXT brings in. */
export const MAX_INCLUDED_RUNS = 200_000;

/**
 * The body of `source` as content for `target`: text, tables and their formatting, under new ids.
 * Whatever names a part or a definition of the other package is left out, and named in `lost`:
 * pictures, charts and other objects, footnotes, endnotes and comments, automatic list numbers,
 * styles `target` does not have, and links that do not lead to the web or an e-mail address.
 * Tracked changes come in as accepted. Fields come in as the text they show, so no field of the
 * other file (a LINK, another INCLUDETEXT) starts to act in this document.
 */
export function includedBlocks(
	source: DocumentModel,
	target: Pick<DocumentModel, 'paragraphStyles' | 'characterStyles' | 'tableStyles'>,
	prefix: string,
): { blocks: Block[]; lost: IncludeLoss[] } {
	let remaining = MAX_INCLUDED_RUNS;
	for (const paragraph of documentParagraphs(source.blocks)) {
		remaining -= 1 + paragraph.runs.length;
		if (remaining < 0) throw new RangeError('The included document is too large.');
	}
	const lost = new Set<IncludeLoss>();
	let serial = 0;
	const id = () => `${prefix}${serial++}`;
	const has = (styles: Record<string, unknown> | undefined, style: string | undefined) => {
		if (style === undefined) return false;
		if (styles && Object.hasOwn(styles, style)) return true;
		lost.add('styles');
		return false;
	};

	const run = (item: TextRun): TextRun | undefined => {
		const {
			revisionSessionId: _session,
			formattingSessionId: _formatSession,
			formatRevision: _formatRevision,
			sourceRunPropertiesXml: _sourceXml,
			restoredRunPropertiesXml: _restoredXml,
			noteReference,
			noteMark,
			noteSeparator,
			field: _field,
			fieldInstanceId: _instance,
			fieldFlags: _flags,
			fieldChar,
			fieldCode,
			formField: _form,
			revision,
			insertion: _insertion,
			commentIds,
			image,
			contentControl: _control,
			outerContentControls: _controls,
			link,
			style,
			...rest
		} = item;
		if (revision?.kind === 'delete' || revision?.kind === 'moveFrom') return undefined;
		if (fieldChar || fieldCode !== undefined) return undefined;
		if (noteReference || commentIds?.length) lost.add('notes');
		if (image) lost.add('objects');
		if (noteReference || noteMark || noteSeparator || image) return undefined;
		const web = link?.href !== undefined && /^(?:https?|mailto):/i.test(link.href);
		if (link && !web) lost.add('links');
		return {
			...rest,
			...(has(target.characterStyles?.styles, style) && { style: style! }),
			...(web && {
				link: { href: link.href!, ...(link.tooltip !== undefined && { tooltip: link.tooltip }) },
			}),
		};
	};

	const paragraph = (item: Paragraph): Paragraph[] => {
		const {
			restoredParagraphPropertiesXml: _restoredXml,
			sourceParagraphPropertiesXml: _sourceXml,
			markRevision,
			markInsertion: _markInsertion,
			numberingRevision: _numberingRevision,
			formatRevision: _formatRevision,
			bookmarks: _bookmarks,
			bookmarkAnchors: _anchors,
			permissions: _permissions,
			contentControl: _control,
			outerContentControls: _controls,
			numbering,
			style,
			...rest
		} = item;
		if (numbering && numbering.numId !== 0) lost.add('lists');
		const runs = item.runs.flatMap((part) => run(part) ?? []);
		if (!runs.length && markRevision?.kind === 'delete') return [];
		return [
			{
				...rest,
				id: id(),
				runs: runs.length ? runs : [{ text: '' }],
				...(has(target.paragraphStyles?.styles, style) && { style: style! }),
			},
		];
	};

	const table = (item: Table): Table => {
		const {
			style,
			contentControl: _control,
			outerContentControls: _controls,
			formatRevision: _formatRevision,
			gridRevision: _gridRevision,
			rowProperties,
			...rest
		} = item;
		const kept = item.rows.flatMap((_, index) =>
			rowProperties?.[index]?.revision?.kind === 'delete' ? [] : [index],
		);
		return {
			...rest,
			id: id(),
			...(has(target.tableStyles?.styles, style) && { style: style! }),
			...(rowProperties && {
				rowProperties: kept.map((index) => {
					const {
						contentControl: _rowControl,
						outerContentControls: _rowControls,
						revision: _revision,
						formatRevision: _rowFormat,
						exceptionsRevision: _exceptions,
						...own
					} = rowProperties[index] ?? {};
					return own;
				}),
			}),
			rows: kept.map((index) =>
				item.rows[index]!.map((cell) => {
					const {
						contentControl: _cellControl,
						cellRevision: _r,
						formatRevision: _f,
						...own
					} = cell;
					// A cell's paragraphs are also among its source blocks: one copy serves both.
					const blocks = copy(cellSourceBlocks(cell));
					if (blocks.at(-1)?.type !== 'paragraph')
						blocks.push({ type: 'paragraph', id: id(), runs: [{ text: '' }] });
					return {
						...own,
						paragraphs: blocks.filter((block): block is Paragraph => block.type === 'paragraph'),
						...(cell.sourceBlocks && { sourceBlocks: blocks }),
					};
				}),
			),
		};
	};

	const copy = (blocks: readonly Block[]): Block[] =>
		blocks.flatMap((block): Block[] => {
			if (block.type === 'paragraph') return paragraph(block);
			const next = table(block);
			return next.rows.length ? [next] : [];
		});

	return { blocks: copy(structuredClone(source.blocks) as Block[]), lost: [...lost] };
}
