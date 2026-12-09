// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
import type { DocumentModel, Paragraph, ParagraphStyleCatalog } from './model';
import { documentParagraphs } from './cell-blocks';
import { isEmptyParagraph } from './paragraph-content';
import type { NumberingCatalog, ParagraphListLabel } from './numbering-model';
import { definedProps } from './defined-props';
import { levelSource, resolveNumberingLevel } from './numbering-parse';
import { NumberingCounters, substituteLvlText } from './numbering-counters';
import { ListNumberFields } from './list-number-fields';
import { resolveStyleNumbering } from './paragraph-styles';

export {
	formatListNumber,
	loadListNumberFormats,
	prepareListNumberFormats,
} from './numbering-list-format';

/** Resolves the paragraph's effective `{ numId, level }`, direct or inherited through its style. */
export function resolveParagraphNumbering(
	paragraph: Paragraph,
	styleCatalog: ParagraphStyleCatalog | undefined,
	numberingCatalog?: NumberingCatalog,
): { numId: number; level: number } | undefined {
	if (paragraph.numbering)
		// `numId="0"` is Word's explicit "no numbering" override; it blocks style inheritance
		// without itself producing a marker.
		return paragraph.numbering.numId > 0 ? paragraph.numbering : undefined;
	if (!styleCatalog) return undefined;
	const inherited = resolveStyleNumbering(paragraph.style, styleCatalog);
	if (!inherited || inherited.numId <= 0) return undefined;
	if (numberingCatalog && paragraph.style && styleCatalog.styles[paragraph.style]) {
		for (let level = 0; level < 9; level++) {
			const definition = resolveNumberingLevel(numberingCatalog, String(inherited.numId), level);
			if (definition?.paragraphStyleId === paragraph.style)
				return { numId: inherited.numId, level };
		}
	}
	return inherited;
}

/** List markers by paragraph id, and the LISTNUM fields counted with the same lists. */
export interface ListNumbering {
	labels: Map<string, ParagraphListLabel>;
	listNumbers: ListNumberFields;
}

/**
 * Computes list markers for every numbered/bulleted paragraph in document order, tracking
 * counter state across the document per `numId`/level, and the LISTNUM fields that count with
 * those lists (a LISTNUM moves its list on, so later markers count it). Purely derived from the
 * model; never mutates it and is never itself part of the saved document.
 */
export function computeListNumbering(model: DocumentModel): ListNumbering {
	const catalog = model.numberingCatalog;
	const labels = new Map<string, ParagraphListLabel>();
	const counters = new NumberingCounters(catalog);
	const listNumbers = new ListNumberFields(counters, catalog);
	// The last section describes the body itself. Its last paragraph is an ordinary list item.
	const sectionBreaks = new Set(
		model.sections?.slice(0, -1).map((section) => section.endsAtBlockId),
	);
	for (const paragraph of documentParagraphs(model.blocks, { skipEmptyMergeContinuations: true })) {
		if (sectionBreaks.has(paragraph.id) && isEmptyParagraph(paragraph)) continue;
		const label = catalog && paragraphLabel(paragraph, model, catalog, counters);
		if (label) labels.set(paragraph.id, label);
		listNumbers.paragraph(
			paragraph,
			label ? { numId: label.numId, level: label.level } : undefined,
		);
	}
	return { labels, listNumbers };
}

/** List markers by paragraph id (see `computeListNumbering`). */
export function computeListLabels(model: DocumentModel): Map<string, ParagraphListLabel> {
	return computeListNumbering(model).labels;
}

/** A paragraph's list marker, its list's counter moved on; undefined when it has none. */
function paragraphLabel(
	paragraph: Paragraph,
	model: DocumentModel,
	catalog: NumberingCatalog,
	counters: NumberingCounters,
): ParagraphListLabel | undefined {
	const numbering = resolveParagraphNumbering(paragraph, model.paragraphStyles, catalog);
	if (!numbering) return undefined;
	// A list has nine levels (0 to 8). Word draws no marker for a deeper `w:ilvl` rather than
	// taking the last level's.
	if (numbering.level > 8) return undefined;
	const numId = String(numbering.numId);
	// A single-level list numbers every `w:ilvl` with its level 0 (R-niveau-absent: lists A and D,
	// ilvl 1 and 2 counted on as 2), 3), …); other list types draw nothing for an undefined level.
	const num = Object.hasOwn(catalog.nums, numId) ? catalog.nums[numId] : undefined;
	const singleLevel = num ? levelSource(catalog, num.abstractNumId)?.singleLevel : undefined;
	const level = singleLevel ? 0 : Math.max(0, numbering.level);
	const def = resolveNumberingLevel(catalog, numId, level);
	if (!def || def.numFmt === 'none') return undefined;
	counters.advance(numId, level, def, catalog);
	const text =
		def.numFmt === 'bullet'
			? def.lvlText
			: substituteLvlText(def.lvlText, numId, level, catalog, counters, Boolean(def.isLgl));
	// The id is file text and the catalog map a plain object: own entries only.
	const bullets = catalog.pictureBullets;
	const id = def.pictureBulletId;
	const picture =
		id !== undefined && bullets && Object.hasOwn(bullets, id) ? bullets[id] : undefined;
	return {
		numId,
		level,
		text,
		...(def.numFmt === 'bullet' ? { bullet: true } : {}),
		suffix: def.suffix ?? 'tab',
		...definedProps({
			alignment: def.lvlJc,
			indentLeftTwips: def.indentLeftTwips,
			hangingTwips: def.hangingTwips,
			firstLineTwips: def.firstLineTwips,
			markerFormat: def.markerFormat,
			tabStopTwips: def.tabStopTwips,
			legacy: def.legacy?.enabled ? def.legacy : undefined,
			picture,
		}),
	};
}

export { displayListLabel } from './symbol-bullets';
