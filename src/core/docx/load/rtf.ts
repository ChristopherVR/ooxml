import type { LoadedDocument, TextRun } from '../model';
import { blocksText } from '../content-controls/controls';
import { resolveDocxLimits, type DocxLoadLimits } from '../package-limits';
import type { HeaderFooterSlots, SectionProperties } from '../section-model';
import { ImportedDocument } from './import-document';
import { RtfBookmarks } from './rtf-bookmarks';
import { isRowWord } from './rtf-cell';
import { COMMENT_GROUPS, RtfComments } from './rtf-comments';
import { RtfFormatting, rtfLabel, subgroups } from './rtf-format';
import { rtfField } from './rtf-fields';
import { RtfFormatChanges } from './rtf-format-changes';
import { RtfRevisions } from './rtf-revisions';
import { RtfStory, rtfPicture, type RtfState } from './rtf-story';
import {
	control,
	destination,
	parseRtf,
	rtfBinaryData,
	rtfDecoder,
	type RtfGroup,
} from './rtf-syntax';
import { rtfLists, rtfStyles } from './rtf-tables';

const NOTICE =
	'This RTF document was converted to DOCX. Some source formatting and objects may differ.';
const SKIP = new Set([
	'fonttbl',
	'colortbl',
	'stylesheet',
	'listtable',
	'listoverridetable',
	'info',
	'generator',
	'shpinst',
	'datastore',
	'listtext',
	'pntext',
	'pn',
	'filetbl',
	'themedata',
	'colorschememapping',
	'xmlnstbl',
	'mmathPr',
	'nonesttables',
]);
const CHARACTERS = new Map([
	['line', '\n'],
	['tab', '\t'],
	['~', '\u00a0'],
	['-', '\u00ad'],
	['_', '\u2011'],
	['emdash', '\u2014'],
	['endash', '\u2013'],
	['bullet', '\u2022'],
	['lquote', '\u2018'],
	['rquote', '\u2019'],
	['ldblquote', '\u201c'],
	['rdblquote', '\u201d'],
]);
const PAGE_KEYS = {
	paperw: 'width',
	paperh: 'height',
	margt: 'marginTop',
	margr: 'marginRight',
	margb: 'marginBottom',
	margl: 'marginLeft',
	pgwsxn: 'width',
	pghsxn: 'height',
	margtsxn: 'marginTop',
	margrsxn: 'marginRight',
	margbsxn: 'marginBottom',
	marglsxn: 'marginLeft',
} as const;

export async function loadRtf(bytes: Uint8Array, limits?: DocxLoadLimits): Promise<LoadedDocument> {
	const imported = await readRtf(bytes, limits, false);
	return imported.open(NOTICE);
}

/** RTF inside a document (`w:altChunk`) is read as a clipboard fragment, with its pictures. */
export interface EmbeddedRtf {
	/** Called for each paragraph; what it throws ends the reading. */
	onParagraph(): void;
}

/** A clipboard fragment needs only the formatted body, without a DOCX conversion. */
export async function readRtf(
	bytes: Uint8Array,
	limits: DocxLoadLimits | undefined,
	clipboard: boolean,
	embedded?: EmbeddedRtf,
): Promise<ImportedDocument> {
	const { zip, maxDocumentPartBytes } = resolveDocxLimits(limits);
	if (bytes.length > Math.min(zip.maxInputBytes, maxDocumentPartBytes))
		throw new Error('RTF exceeds the document size limit.');
	const root = parseRtf(bytes);
	const imported = new ImportedDocument(zip);
	if (embedded) imported.onParagraph = embedded.onParagraph;
	let decode: (raw: string) => string;
	try {
		decode = rtfDecoder(control(root, 'ansicpg') ?? destinationOfEncoding(root));
	} catch {
		decode = rtfDecoder(1252);
		imported.model.warnings.push('The RTF code page is unsupported; Windows-1252 was used.');
	}
	const formatting = new RtfFormatting(root, decode);
	for (const { id, group } of clipboard ? [] : formatting.embeddedFonts) {
		const family = formatting.fonts.get(id);
		const data = rtfBinaryData(group, zip.maxEntryBytes);
		if (!family || !data || !(await imported.fonts.add(family, data)))
			imported.model.warnings.push('Some RTF fonts could not be embedded in the converted DOCX.');
	}
	const styles = rtfStyles(root, imported.model, formatting, decode);
	const lists = rtfLists(root, imported.model, formatting, decode);
	const state: RtfState = { run: {}, para: {}, uc: 1, level: 0, inTable: false };
	imported.palette = formatting.colors;
	const revisions = new RtfRevisions(root, decode);
	if (!clipboard) imported.revisions = revisions;
	const formatChanges = clipboard
		? undefined
		: new RtfFormatChanges(formatting, { ...styles, lists }, revisions);
	// Bookmark names are the document's, so its stories share them.
	const bookmarkNames = new Set<string>();
	const bookmarksOf = () => (clipboard ? undefined : new RtfBookmarks(bookmarkNames));
	const bookmarks = bookmarksOf();
	const body = new RtfStory(imported, undefined, bookmarks, formatChanges);
	const comments = clipboard ? undefined : new RtfComments(imported.model);
	const sections: SectionProperties[] = [];
	let headers: HeaderFooterSlots = {};
	let footers: HeaderFooterSlots = {};
	let sectionType: SectionProperties['type'] = 'nextPage';
	let titlePage = false;
	let sectionPage = { ...imported.model.page };

	function section(): void {
		const end = body.blocks.at(-1);
		if (!end || sections.at(-1)?.endsAtBlockId === end.id) return;
		sections.push({
			...imported.section(end.id, sectionPage),
			type: sectionType,
			headers,
			footers,
			titlePage,
		});
		headers = {};
		footers = {};
	}

	function walk(group: RtfGroup, current: RtfState, story: RtfStory): void {
		let raw: string[] = [];
		let preferredPicture = false;
		// A pasted or embedded fragment is taken as if its changes were accepted.
		const dropped = () => clipboard && current.revision?.deleted === true;
		const revised = (run: TextRun): TextRun => {
			const revision = imported.revisions?.of(current.revision);
			return revision ? { ...run, revision } : run;
		};
		const append = (added: TextRun) => {
			if (dropped()) return;
			const run = revised(added);
			if (story === body) comments?.track(run);
			story.runs.push(run);
		};
		const emit = (text: string) => {
			text = text.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]/g, '\ufffd');
			if (text) {
				const formatted =
					story.noteKind === 'comment' || dropped() ? undefined : formatChanges?.run(current);
				append({
					...current.run,
					text,
					...(current.characterStyle && { style: current.characterStyle }),
					...(current.field && { field: current.field, fieldInstanceId: current.fieldInstanceId! }),
					...(current.link && { link: current.link }),
					...(formatted && { formatRevision: formatted }),
				});
			}
		};
		const flush = () => {
			if (raw.length) emit(decode(raw.join('')));
			raw = [];
		};
		for (const item of group.items) {
			if (item.kind === 'text') {
				raw.push(item.data.slice(story.fallback));
				story.fallback = Math.max(0, story.fallback - item.data.length);
				continue;
			}
			flush();
			if (item.kind === 'group') {
				story.fallback = 0;
				const dest = destination(item);
				const child = { ...current, run: { ...current.run }, para: { ...current.para } };
				if (dest && COMMENT_GROUPS.has(dest)) {
					if (story === body && comments) {
						comments.group(
							dest,
							item,
							() => {
								const part = new RtfStory(imported, 'comment');
								const initial = { ...state, run: {}, para: {}, uc: current.uc, inTable: false };
								walk(item, initial, part);
								part.finish(initial);
								return blocksText(part.blocks);
							},
							story.runs,
						);
					} else if (!clipboard && dest === 'annotation') {
						imported.model.warnings.push('An RTF comment outside the main text was skipped.');
					}
				} else if (dest === 'oldcprops' || dest === 'oldpprops') {
					if (story.noteKind !== 'comment') formatChanges?.previous(dest, item, current);
				} else if (dest === 'bkmkstart' || dest === 'bkmkend') {
					const name = rtfLabel(item, decode, current.uc).trim();
					story.bookmarks?.add(dest === 'bkmkstart' ? 'start' : 'end', name, story.runs.length);
				} else if (dest === 'nesttableprops') {
					// Nested definitions follow the cell contents. The surrounding
					// paragraph may already have returned to the parent depth.
					const depth = story.nestedDepth;
					for (const token of item.items) {
						if (token.kind !== 'control') continue;
						if (token.word === 'nestrow') story.endRow(current, depth);
						else story.property(token, depth);
					}
				} else if (dest === 'field') {
					const field = rtfField(
						item,
						child,
						imported,
						decode,
						clipboard || story.noteKind === 'comment',
					);
					for (const run of field.code) story.runs.push(revised(run));
					if (field.result) walk(field.result, child, story);
					if (field.end) story.runs.push(revised(field.end));
				} else if (dest === 'pict' || dest === 'shppict' || dest === 'nonshppict') {
					if ((clipboard && !embedded) || dropped() || story.noteKind === 'comment') continue;
					const part =
						dest === 'pict' ? item : subgroups(item).find((group) => destination(group) === 'pict');
					const picture: TextRun | undefined =
						part && !(dest === 'nonshppict' && preferredPicture)
							? rtfPicture(part, imported, zip.maxEntryBytes)
							: undefined;
					if (picture) append(picture);
					else if (dest !== 'nonshppict' || !preferredPicture)
						imported.model.warnings.push('An unsupported RTF picture was skipped.');
					preferredPicture = dest === 'shppict' && !!picture;
				} else if (dest === 'footnote' && !story.noteKind) {
					if (dropped()) continue;
					const kind = item.items.some(
						(token) => token.kind === 'control' && token.word === 'ftnalt',
					)
						? 'endnote'
						: 'footnote';
					const note = new RtfStory(imported, kind, bookmarksOf(), formatChanges);
					const noteState = { ...child, para: {}, inTable: false };
					delete noteState.numId;
					delete noteState.paraChange;
					walk(item, noteState, note);
					note.finish(noteState);
					append(imported.note(kind, note.blocks));
					note.bookmarks?.finish();
				} else if (dest === 'object' || dest === 'shp' || dest === 'footnote') {
					imported.model.warnings.push('Some RTF objects or annotations were skipped.');
				} else if (story === body && /^(header|footer)[lrf]?$/.test(dest ?? '')) {
					const kind = dest!.startsWith('header') ? 'header' : 'footer';
					const target = kind === 'header' ? headers : footers;
					const slot = dest!.endsWith('l') ? 'even' : dest!.endsWith('f') ? 'first' : 'default';
					const part = new RtfStory(imported, undefined, bookmarksOf(), formatChanges);
					walk(item, child, part);
					part.finish(child);
					part.bookmarks?.finish();
					target[slot] = imported.story(kind, part.blocks);
					if (slot === 'even') imported.model.evenAndOddHeaders = true;
				} else if (dest === 'upr') {
					const choices = subgroups(item);
					const preferred = choices.find((part) => destination(part) === 'ud') ?? choices[0];
					if (preferred) walk(preferred, child, story);
				} else if (
					!SKIP.has(dest ?? '') &&
					!(item.items[0]?.kind === 'control' && item.items[0].word === '*')
				) {
					walk(item, child, story);
				}
				if (dest !== 'shppict') preferredPicture = false;
				story.fallback = 0;
				continue;
			}
			if (item.kind !== 'control') continue;
			const { word, value } = item;
			const character = CHARACTERS.get(word);
			if (story.fallback && (character !== undefined || word.length === 1)) {
				story.fallback--;
				continue;
			}
			story.fallback = 0;
			if (character !== undefined) {
				emit(character);
				continue;
			}
			if (
				story === body &&
				Object.hasOwn(PAGE_KEYS, word) &&
				value !== undefined &&
				value >= 0 &&
				value <= 31680
			) {
				const key = PAGE_KEYS[word as keyof typeof PAGE_KEYS];
				if ((key !== 'width' && key !== 'height') || value > 0) {
					sectionPage[key] = value / 15;
					if (!word.endsWith('sxn')) imported.model.page[key] = value / 15;
				}
				continue;
			}
			switch (word) {
				case 'chftn':
					if (story.noteKind && story.noteKind !== 'comment')
						append({ text: '', noteMark: story.noteKind });
					break;
				case 'u':
					if (value !== undefined && Number.isInteger(value)) {
						// Keep UTF-16 surrogate pairs together, including intervening fallback bytes.
						const character = String.fromCharCode(value);
						const last = story.runs.at(-1);
						if (/^[\udc00-\udfff]$/.test(character) && last && /[\ud800-\udbff]$/.test(last.text))
							last.text += character;
						else emit(character);
					}
					story.fallback = current.uc;
					break;
				case 'uc':
					if (value !== undefined && value >= 0 && value <= 255) current.uc = value;
					break;
				case 'plain':
					current.run = {};
					delete current.revision;
					delete current.characterStyle;
					delete current.runChange;
					break;
				case 'pard':
					current.para = {};
					delete current.style;
					delete current.numId;
					current.level = 0;
					current.inTable = false;
					delete current.tableDepth;
					delete current.paraChange;
					break;
				case 's': {
					const id = styles.paragraph.get(value ?? -1);
					if (id) current.style = id;
					break;
				}
				case 'cs': {
					const id = styles.character.get(value ?? -1);
					if (id) current.characterStyle = id;
					break;
				}
				case 'ls': {
					const id = lists.get(value ?? -1);
					if (id) current.numId = id;
					else delete current.numId;
					break;
				}
				case 'ilvl':
					if (value !== undefined && value >= 0 && value < 9) current.level = value;
					break;
				case 'par':
					// Without its mark a paragraph runs on into the next.
					if (!dropped()) story.paragraph(current);
					break;
				case 'page':
				case 'column':
					append({ text: '', break: word });
					break;
				case 'intbl':
					current.inTable = value !== 0;
					break;
				case 'itap':
					if (value === undefined || value < 0) break;
					if (value > 32) throw new Error('RTF table nesting exceeds the supported depth.');
					current.tableDepth = value;
					current.inTable = value > 0;
					break;
				case 'nestcell':
					story.endCell(current, Math.max(2, current.tableDepth ?? story.nestedDepth));
					break;
				case 'nestrow':
					story.endRow(current, Math.max(2, current.tableDepth ?? story.nestedDepth));
					break;
				case 'cell':
					story.endCell(current);
					break;
				case 'row':
					story.endRow(current);
					current.inTable = false;
					delete current.tableDepth;
					break;
				case 'sect':
					if (story === body) {
						story.finish(current);
						section();
					}
					break;
				case 'sectd':
					if (story === body) {
						sectionPage = { ...imported.model.page };
						sectionType = 'nextPage';
						titlePage = false;
					}
					break;
				case 'sbknone':
					sectionType = 'continuous';
					break;
				case 'sbkeven':
					sectionType = 'evenPage';
					break;
				case 'sbkodd':
					sectionType = 'oddPage';
					break;
				case 'titlepg':
					titlePage = value !== 0;
					break;
				default: {
					if (isRowWord(word)) {
						story.property(item);
						break;
					}
					if (formatChanges?.read(item, current)) break;
					const revision = revisions.read(item, current.revision);
					if (revision) current.revision = revision;
					else formatting.apply(item, current.run, current.para);
				}
			}
		}
		flush();
	}

	walk(root, state, body);
	body.finish(state);
	if (formatChanges?.limited)
		imported.model.warnings.push(
			'This RTF document has more tracked formatting changes than are imported; the rest were left out.',
		);
	comments?.finish();
	bookmarks?.finish();
	section();
	imported.model.blocks = body.blocks;
	if (sections.length) imported.model.sections = sections;
	return imported;
}

function destinationOfEncoding(root: RtfGroup): number {
	for (const item of root.items) {
		if (item.kind !== 'control') continue;
		if (item.word === 'mac') return 10000;
		if (item.word === 'pc') return 437;
		if (item.word === 'pca') return 850;
	}
	return 1252;
}
