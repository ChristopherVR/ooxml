// The fields that show another file: INCLUDETEXT and INCLUDEPICTURE (ECMA-376 Part 1,
// 17.16.5) and their older names INCLUDE and IMPORT. This module only reads the instruction
// and turns a document that is already loaded into content for another one. It opens nothing: an
// application that wants these fields updated supplies the files (`WordFieldFileSource`).
import { fieldTokens } from './field-instruction';
import { cellSourceBlocks } from './cell-blocks';
import { includedFormula } from './equation-content';
import type { Block, DocumentModel, Paragraph, SectionProperties, Table, TextRun } from './model';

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
export type IncludeLoss = 'objects' | 'notes' | 'lists' | 'styles' | 'links' | 'sections';

/** Whether any header (or footer) of a section holds something. */
const shown = (slots: SectionProperties['headers']) => Object.values(slots ?? {}).some(Boolean);

/** The most content one INCLUDETEXT brings in, as `contentSize` counts it. */
export const MAX_INCLUDED_RUNS = 200_000;

/** How many characters or values count as much as one more run. */
const UNIT = 256;

/** The characters and values `value` carries, however deep. */
function weight(value: unknown): number {
	if (typeof value === 'string') return value.length;
	if (typeof value !== 'object' || value === null) return 1;
	if (ArrayBuffer.isView(value)) return value.byteLength;
	let sum = 1;
	if (Array.isArray(value)) for (const item of value) sum += weight(item);
	else for (const key in value) sum += weight(value[key as keyof typeof value]);
	return sum;
}

const units = (value: unknown) => 1 + Math.floor(weight(value) / UNIT);

/**
 * What `blocks` cost to copy, which the limits here count: one for each paragraph, run, table, row
 * and cell, and one more for every 256 characters or values it carries, whatever they are (text, an
 * equation's markup, stored properties).
 */
export function contentSize(blocks: readonly Block[]): number {
	let size = 0;
	for (const block of blocks) {
		if (block.type === 'paragraph') {
			const { runs, ...own } = block;
			size += units(own);
			for (const run of runs) size += units(run);
			continue;
		}
		const { rows, ...own } = block;
		size += units(own) + rows.length;
		for (const row of rows)
			for (const cell of row) {
				const { paragraphs: _paragraphs, sourceBlocks: _blocks, ...rest } = cell;
				size += units(rest) + contentSize(cellSourceBlocks(cell));
			}
	}
	return size;
}

/**
 * The runs in the instructions of the complex fields of `blocks` (not of the tables among them): a
 * field nested in an instruction, such as the MERGEFIELD an IF compares, has a result Word never
 * shows. A field without its end or separator hides nothing.
 */
function instructionRuns(blocks: readonly Block[]): Set<TextRun> {
	const runs = blocks.flatMap((block) =>
		block.type === 'paragraph' ? block.runs.filter(({ revision }) => !deleted(revision)) : [],
	);
	/** How many instructions begin (or end) at each run. */
	const edges = new Int32Array(runs.length + 1);
	const open: { begin: number; separated: boolean }[] = [];
	runs.forEach(({ fieldChar }, at) => {
		if (fieldChar === 'begin') open.push({ begin: at, separated: false });
		else if (fieldChar) {
			const field = fieldChar === 'end' ? open.pop() : open.at(-1);
			if (!field || field.separated) return;
			field.separated = true;
			edges[field.begin]!++;
			edges[at]!--;
		}
	});
	let depth = 0;
	return new Set(runs.filter((_, at) => (depth += edges[at]!) > 0));
}

const deleted = (revision: TextRun['revision']) =>
	revision?.kind === 'delete' || revision?.kind === 'moveFrom';

/**
 * The body of `source` as content for `target`: text, tables and their formatting, under new ids.
 * Whatever names a part or a definition of the other package is left out, and named in `lost`:
 * pictures, charts and other objects (and an equation holding a field, a link or an object),
 * footnotes, endnotes and comments, automatic list numbers, styles `target` does not have, links
 * that do not lead to the web or an e-mail address, and the sections of `source` with their
 * headers and footers.
 * Tracked changes come in as accepted. Fields come in as the text they show, so no field of the
 * other file (a LINK, another INCLUDETEXT) starts to act in this document.
 */
export function includedBlocks(
	source: Pick<DocumentModel, 'blocks' | 'sections'>,
	target: Pick<DocumentModel, 'paragraphStyles' | 'characterStyles' | 'tableStyles'>,
	prefix: string,
): { blocks: Block[]; lost: IncludeLoss[] } {
	if (contentSize(source.blocks) > MAX_INCLUDED_RUNS)
		throw new RangeError('The included document is too large.');
	const lost = new Set<IncludeLoss>();
	const sections = source.sections ?? [];
	if (
		sections.length > 1 ||
		sections.some(({ headers, footers }) => shown(headers) || shown(footers))
	)
		lost.add('sections');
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
		if (deleted(revision)) return undefined;
		if (fieldChar || fieldCode !== undefined) return undefined;
		if (noteReference || commentIds?.length) lost.add('notes');
		const omml = rest.equation && includedFormula(rest.equation.omml);
		const foreign = image || (rest.equation && omml === undefined);
		if (foreign) lost.add('objects');
		if (noteReference || noteMark || noteSeparator || foreign) return undefined;
		const web = link?.href !== undefined && /^(?:https?|mailto):/i.test(link.href);
		if (link && !web) lost.add('links');
		return {
			...rest,
			...(rest.equation && omml !== undefined && { equation: { ...rest.equation, omml } }),
			...(has(target.characterStyles?.styles, style) && { style: style! }),
			...(web && {
				link: { href: link.href!, ...(link.tooltip !== undefined && { tooltip: link.tooltip }) },
			}),
		};
	};

	const paragraph = (item: Paragraph, hidden: ReadonlySet<TextRun>): Paragraph[] => {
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
		const runs = item.runs.flatMap((part) => (hidden.has(part) ? [] : (run(part) ?? [])));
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

	const copy = (blocks: readonly Block[]): Block[] => {
		const hidden = instructionRuns(blocks);
		return blocks.flatMap((block): Block[] => {
			if (block.type === 'paragraph') return paragraph(block, hidden);
			const next = table(block);
			return next.rows.length ? [next] : [];
		});
	};

	return { blocks: copy(structuredClone(source.blocks) as Block[]), lost: [...lost] };
}
