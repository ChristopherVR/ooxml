// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Paragraph/table/run parsing shared by the main document body, headers, footers, footnotes and
// endnotes (moved out of parse.ts so every container can reuse the identical parser).
import { alternateFallbackText } from './alternate-text';
import {
	isCommentEdgeRun,
	resolveCommentEdges,
	trackBlockCommentAnchor,
	withoutCommentEdges,
} from './comment-points';
import type { Block, Paragraph, Revision, Table, TextRun } from './model';
import { first, getW, isElement, named, buildXml, type XmlElement } from './xml';
import { runPropertiesHaveUnknownContent } from './write-run-validation';
import { breakClear, classifyBreak, isCachedPageBreak } from './breaks';
import { customNoteReference } from './custom-note-mark';
import { parseDirectRunProperties } from './run-properties';
import { parseDirectParagraphProperties } from './paragraph-properties';
import { parseTable as parseTableWithFidelity } from './parse-table';
import { parseDrawing, type DrawingContext } from './drawing';
import { resolveHyperlink, parseSimpleHyperlinkField } from './hyperlink';
import { paragraphBookmarkNames } from './bookmarks';
import { blockBookmarkReader } from './block-bookmarks';
import { readBlockBookmarkEnd, readParagraphBookmarkAnchors } from './bookmark-anchors';
import {
	readBlockPermissionMarkers,
	readParagraphPermissionMarkers,
	resolvePermissions,
} from './permissions';
import {
	applyFieldResult,
	createFieldTracker,
	runFieldInstruction,
	storyFieldResults,
	type FieldResultMetadata,
} from './field-runs';
import { parseEquation } from './equation';
import { parseRuby } from './ruby';
import { parseInlineControl, flatChildren } from './parse-content-control';
import { parseFieldFlags } from './field-flags';
import { parseFormField } from './form-fields';
import { isAnnotationWrapper } from './inline-markers';
import { positionText } from './inline-marker-positions';
import { runPositionalTab, runSymbol, runSymbols, runTextAndHyphens } from './special-characters';
import {
	collectParagraphRuns,
	type OpenMoves,
	paragraphFormatRevision,
	paragraphNumberingRevision,
	paragraphMarkInsertion,
	paragraphMarkRevision,
	runFormatRevision,
} from './parse-revisions';

/**
 * Package context (relationships, content types, media parts) for the container currently being
 * parsed. Only the main document body supplies one; headers, footers and notes have their own
 * relationship parts, so their drawings and external links are not resolved.
 */
let activeContext: DrawingContext | undefined;
/** Comment ranges open at the current position in the part being parsed; ranges may span paragraphs. */
let openComments: string[] | undefined;
let openMoves: OpenMoves | undefined;

/** Content children of a run other than its `rPr`, used to detect single-purpose runs. */
function runContent(node: XmlElement): XmlElement[] {
	return Array.from(node.childNodes)
		.filter(isElement)
		.filter((child) => child.localName !== 'rPr' && !isCachedPageBreak(child))
		.flatMap((child) => alternateFallbackText(child) ?? [child]);
}

/** The run's drawing, looking inside `mc:AlternateContent` at the `mc:Choice` Word 2010+ reads. */
function findDrawing(content: XmlElement[]): XmlElement | undefined {
	for (const child of content) {
		if (named(child, 'drawing') || named(child, 'pict') || named(child, 'object')) return child;
		if (child.localName !== 'AlternateContent') continue;
		const choice = Array.from(child.childNodes)
			.filter(isElement)
			.find((node) => node.localName === 'Choice');
		const found = choice && findDrawing(Array.from(choice.childNodes).filter(isElement));
		if (found) return found;
	}
	return undefined;
}

/** The drawing context with this parser for a text box's content, in the same package context. */
function textBoxContext(context: DrawingContext): DrawingContext {
	return {
		...context,
		parseBlocks: (container, idPrefix) => parseBlocksFromContainer(container, idPrefix, context),
	};
}

function parseRun(node: XmlElement, revision?: Revision): TextRun {
	const props = first(node, 'rPr');
	const content = runContent(node);
	const drawing = findDrawing(content);
	if (drawing && activeContext) {
		const run: TextRun = {
			text: '',
			image: parseDrawing(drawing, textBoxContext(activeContext)),
			...parseDirectRunProperties(props),
		};
		if (props && runPropertiesHaveUnknownContent(props))
			run.sourceRunPropertiesXml = buildXml(props);
		const runRevision = revision ?? runFormatRevision(props);
		if (runRevision) run.revision = runRevision;
		if (revision) {
			const formatRevision = runFormatRevision(props);
			if (formatRevision) run.formatRevision = formatRevision;
		}
		return run;
	}
	let breakKind: 'page' | 'column' | undefined;
	let clear: TextRun['breakClear'];
	let noteReference = customNoteReference(content);
	let noteMark: TextRun['noteMark'];
	let noteSeparator: TextRun['noteSeparator'];
	let fieldChar: TextRun['fieldChar'];
	const fieldCode = runFieldInstruction(content);
	const only = content.length === 1 ? content[0] : undefined;
	if (only) {
		if (named(only, 'br')) {
			const kind = classifyBreak(only);
			if (kind === 'page' || kind === 'column') breakKind = kind;
			clear = breakClear(only);
		} else if (named(only, 'footnoteReference')) {
			const id = getW(only, 'id');
			if (id) noteReference = { kind: 'footnote', id };
		} else if (named(only, 'endnoteReference')) {
			const id = getW(only, 'id');
			if (id) noteReference = { kind: 'endnote', id };
		} else if (named(only, 'footnoteRef')) noteMark = 'footnote';
		else if (named(only, 'endnoteRef')) noteMark = 'endnote';
		else if (named(only, 'separator')) noteSeparator = 'separator';
		else if (named(only, 'continuationSeparator')) noteSeparator = 'continuationSeparator';
		else if (named(only, 'fldChar')) {
			const type = getW(only, 'fldCharType');
			if (type === 'begin' || type === 'separate' || type === 'end') fieldChar = type;
		}
	}
	const ruby = only && named(only, 'ruby') ? parseRuby(only) : undefined;
	const payload =
		ruby || breakKind || noteReference || noteMark || fieldChar || fieldCode !== undefined
			? { text: '' }
			: runTextAndHyphens(content);
	const run: TextRun = {
		...payload,
		...(ruby ? { ruby } : {}),
		...parseDirectRunProperties(props),
	};
	const symbol = runSymbol(content);
	if (symbol) run.symbol = symbol;
	else if (symbol === null) {
		const symbols = runSymbols(content);
		if (symbols) run.symbols = symbols;
	}
	const positionalTab = runPositionalTab(content);
	if (positionalTab) run.positionalTab = positionalTab;
	if (props && runPropertiesHaveUnknownContent(props)) run.sourceRunPropertiesXml = buildXml(props);
	if (breakKind) run.break = breakKind;
	if (clear) run.breakClear = clear;
	if (noteReference) run.noteReference = noteReference;
	if (noteMark) run.noteMark = noteMark;
	if (noteSeparator) run.noteSeparator = noteSeparator;
	if (fieldChar) {
		run.fieldChar = fieldChar;
		const flags = parseFieldFlags(only!);
		if (flags) run.fieldFlags = flags;
		const data = fieldChar === 'begin' ? first(only, 'ffData') : undefined;
		const formField = data && parseFormField(data);
		if (formField) run.formField = formField;
	}
	if (fieldCode !== undefined) run.fieldCode = fieldCode;
	const runRevision = revision ?? runFormatRevision(props);
	if (runRevision) run.revision = runRevision;
	if (revision) {
		const formatRevision = runFormatRevision(props);
		if (formatRevision) run.formatRevision = formatRevision;
	}
	return run;
}

function parseParagraph(node: XmlElement, id: string, fields?: FieldResultMetadata): Paragraph {
	const props = first(node, 'pPr');
	let simpleFieldIndex = 0;
	let complexFieldIndex = 0;
	// Without the story's scan, the fields of this paragraph are followed here.
	const story: FieldResultMetadata = fields ?? {
		results: new WeakMap(),
		owners: new WeakMap(),
		ids: new WeakMap(),
	};
	const trackField = createFieldTracker(story.owners);
	const defaultRevisionSession = getW(node, 'rsidRDefault');
	const parseInlineRun = (element: XmlElement, revision?: Revision): TextRun => {
		const run = parseRun(element, revision);
		const revisionSession = getW(element, 'rsidR') ?? defaultRevisionSession;
		if (revisionSession && /^[0-9a-f]{8}$/i.test(revisionSession))
			run.revisionSessionId = revisionSession.toUpperCase();
		const formattingSession = getW(element, 'rsidRPr');
		if (formattingSession && /^[0-9a-f]{8}$/i.test(formattingSession))
			run.formattingSessionId = formattingSession.toUpperCase();
		const result = fields ? fields.results.get(element) : trackField(element);
		applyFieldResult(run, result);
		// A complex field's identity, numbered in the paragraph where it is first met (its `begin`),
		// shared by its markers, instruction and result: the innermost field's for a nested one.
		const owner = story.owners.get(element);
		if (owner) {
			let fieldId = story.ids.get(owner);
			if (!fieldId) story.ids.set(owner, (fieldId = `${id}:field-${complexFieldIndex++}`));
			// A run with only properties (a table of contents entry's PAGEREF holds one before its
			// separator) gets none: it stays an empty run the editor leaves out, and the paragraph
			// keeps its source XML when it comes back so (`equivalentBlocks`).
			if (positionText(run) !== '') run.fieldInstanceId = fieldId;
		}
		return run;
	};
	const resolveInlineLink = (hyperlink: XmlElement) => {
		if (!activeContext) return undefined;
		const link = resolveHyperlink(hyperlink, activeContext.rels);
		return link.href !== undefined || link.anchor !== undefined || link.relationshipId !== undefined
			? link
			: undefined;
	};
	const attachBidiControl = (element: XmlElement, runs: TextRun[]): TextRun[] => {
		const isDir = named(element, 'dir');
		const isBdo = named(element, 'bdo');
		if (!isDir && !isBdo) return runs;
		const direction = getW(element, 'val') === 'rtl' ? 'rtl' : 'ltr';
		const control = { kind: isBdo ? 'bdo' : 'dir', direction } as const;
		return runs.map((run) => ({
			...run,
			bidiControls: run.bidiControls ? [control, ...run.bidiControls] : [control],
		}));
	};
	// A simple field's cached result: runs, equations, and the runs smart tags and custom XML wrap.
	const parseFieldResult = (child: XmlElement): TextRun[] | undefined => {
		const equation = parseEquation(child);
		if (equation) return [equation];
		if (!isAnnotationWrapper(child)) return undefined;
		return attachBidiControl(
			child,
			collectParagraphRuns(child, parseRun, parseFieldResult, undefined, openComments, openMoves)
				.runs,
		);
	};
	const parseOther = (item: XmlElement): TextRun[] | undefined => {
		if (named(item, 'sdt'))
			return parseInlineControl(
				item,
				parseInlineRun,
				parseOther,
				resolveInlineLink,
				openComments,
				openMoves,
			);
		const equation = parseEquation(item);
		if (equation) return [equation];
		// Smart tags and inline custom XML only annotate the runs they wrap; dir/bdo also carry bidi control.
		if (isAnnotationWrapper(item))
			return attachBidiControl(
				item,
				collectParagraphRuns(
					item,
					parseInlineRun,
					parseOther,
					resolveInlineLink,
					openComments,
					openMoves,
				).runs,
			);
		if (!named(item, 'fldSimple')) return undefined;
		const instr = getW(item, 'instr') ?? '';
		const link = parseSimpleHyperlinkField(instr);
		const { runs: results } = collectParagraphRuns(
			item,
			parseRun,
			parseFieldResult,
			undefined,
			openComments,
			openMoves,
		);
		if (link) return results.map((run) => ({ ...run, link }));
		const field = { instr: instr.trim(), simple: true };
		const flags = parseFieldFlags(item);
		const fieldState = flags ? { fieldFlags: flags } : {};
		const fieldInstanceId = `${id}:simple-field-${simpleFieldIndex++}`;
		if (
			results.every(
				(run) =>
					!run.text &&
					!run.equation &&
					!run.ruby &&
					!run.image &&
					!run.break &&
					!run.noteReference &&
					!run.noteMark &&
					!run.fieldChar &&
					run.fieldCode === undefined,
			)
		) {
			// Empty text cannot carry a field mark in an editor. Reuse complex field markers
			// so the instruction survives the model/editor round trip without visible text.
			return [
				{ text: '', fieldChar: 'begin', fieldInstanceId, ...fieldState },
				{ text: '', fieldCode: instr, fieldInstanceId },
				{ text: '', fieldChar: 'separate', fieldInstanceId },
				...results.map((run) => ({ ...run, fieldInstanceId })),
				{ text: '', fieldChar: 'end', fieldInstanceId },
			];
		}
		return results.map((run) => ({ ...run, field, fieldInstanceId, ...fieldState }));
	};
	const { runs: anchored } = collectParagraphRuns(
		node,
		parseInlineRun,
		parseOther,
		resolveInlineLink,
		openComments,
		openMoves,
	);
	// Markers are read against the runs the source slots hold; comment points join them after.
	const runs = withoutCommentEdges(anchored);
	if (!runs.length) runs.push({ text: '' });
	const paragraph: Paragraph = { type: 'paragraph', id, runs };
	if (props) paragraph.sourceParagraphPropertiesXml = buildXml(props);
	const directNames = paragraphBookmarkNames(node, paragraph);
	const bookmarks = readParagraphBookmarkAnchors(node, paragraph) ?? directNames;
	if (bookmarks.length) paragraph.bookmarks = bookmarks;
	readParagraphPermissionMarkers(node, paragraph);
	if (anchored.some(isCommentEdgeRun)) paragraph.runs = resolveCommentEdges(anchored);
	const markRevision = paragraphMarkRevision(props, runs, openMoves);
	if (markRevision) paragraph.markRevision = markRevision;
	const markInsertion = paragraphMarkInsertion(props);
	if (markInsertion) paragraph.markInsertion = markInsertion;
	const numberingRevision = paragraphNumberingRevision(props);
	if (numberingRevision) paragraph.numberingRevision = numberingRevision;
	const formatRevision = paragraphFormatRevision(props);
	if (formatRevision) paragraph.formatRevision = formatRevision;
	Object.assign(paragraph, parseDirectParagraphProperties(props));
	return paragraph;
}

function parseTable(node: XmlElement, id: string, fields?: FieldResultMetadata): Table {
	return parseTableWithFidelity(node, id, (paragraph, paragraphId) =>
		parseParagraph(paragraph, paragraphId, fields),
	);
}

/**
 * Parses every `w:p`/`w:tbl` direct child of a container (the document body, a header/footer
 * part's root, or a footnote/endnote element) into blocks, reusing one paragraph/table parser
 * everywhere. `idPrefix` namespaces ids so header/footer/note blocks never collide with the body.
 * A caller that already scanned the story can pass `false` for `hasComplexFields` to skip its
 * field-result scan.
 */
export function parseBlocksFromContainer(
	container: XmlElement,
	idPrefix = '',
	context?: DrawingContext,
	hasComplexFields = true,
): Block[] {
	const previous = activeContext;
	const previousComments = openComments;
	const previousMoves = openMoves;
	activeContext = context;
	openComments = [];
	openMoves = { moveFrom: [], moveTo: [] };
	try {
		const fields = hasComplexFields ? storyFieldResults(container) : undefined;
		return parseContainer(container, idPrefix, fields);
	} finally {
		activeContext = previous;
		openComments = previousComments;
		openMoves = previousMoves;
	}
}

function parseContainer(
	container: XmlElement,
	idPrefix: string,
	fields: FieldResultMetadata | undefined,
): Block[] {
	const blocks: Block[] = [];
	const bookmarks = blockBookmarkReader();
	let markers: XmlElement[] = [];
	let index = 0;
	for (const { element: node, control, outer } of flatChildren(container, [
		'p',
		'tbl',
		'permStart',
		'permEnd',
		'bookmarkStart',
		'commentRangeStart',
		'commentRangeEnd',
		'bookmarkEnd',
	])) {
		if (trackBlockCommentAnchor(node, openComments)) continue;
		if (named(node, 'permStart') || named(node, 'permEnd')) {
			markers.push(node);
			continue;
		}
		if (named(node, 'bookmarkStart')) {
			bookmarks.marker(node);
			continue;
		}
		if (named(node, 'bookmarkEnd')) {
			readBlockBookmarkEnd(node, blocks.at(-1));
			continue;
		}
		const block = named(node, 'p')
			? parseParagraph(node, `${idPrefix}p${index++}`, fields)
			: parseTable(node, `${idPrefix}t${index++}`, fields);
		if (control) block.contentControl = control;
		if (outer) block.outerContentControls = outer.map((entry) => entry.control);
		if (markers.length) {
			readBlockPermissionMarkers(markers, blocks.at(-1), block);
			markers = [];
		}
		bookmarks.block(block);
		blocks.push(block);
	}
	bookmarks.end();
	readBlockPermissionMarkers(markers, blocks.at(-1));
	resolvePermissions(blocks);
	return blocks;
}

export { parseParagraph, parseTable };
