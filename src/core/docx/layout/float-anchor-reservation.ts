import type { LayoutBlock, LayoutFloat, LayoutParagraph, LayoutSection } from './input';
import { hasFramedTableRows } from './adapt-table-floating';
import type { LayoutPageBox } from './result';
import { sameExclusions, type Exclusion } from './wrap';

type WrapMap = Map<number, Exclusion[]>;

function ordinaryPicture(drawing: LayoutFloat): boolean {
	return (
		!!drawing.partName &&
		drawing.contentType.startsWith('image/') &&
		!drawing.textBox &&
		!drawing.chart
	);
}

function fixedCaption(drawing: LayoutFloat): boolean {
	const box = drawing.textBox;
	return (
		!!box &&
		!box.link &&
		!box.textWarp &&
		!box.wordArt &&
		(!box.autofit || box.autofit === 'none') &&
		drawing.chart?.pageShape?.kind === 'rect' &&
		box.blocks.length > 0 &&
		box.blocks.every((block) => block.type === 'paragraph')
	);
}

function plainCellParagraph(paragraph: LayoutParagraph): boolean {
	return !paragraph.footnotes?.length && !paragraph.floats?.length && !paragraph.textFrame;
}

/** Ordinary in-flow tables cannot carry a floating or footnote story across the section boundary. */
export function isPlainWrapTable(block: LayoutBlock): boolean {
	return (
		block.kind === 'table' &&
		block.rows.length > 0 &&
		!block.floating &&
		!hasFramedTableRows(block) &&
		block.rows.every(
			(row) =>
				(!row.mergedRowMark || plainCellParagraph(row.mergedRowMark.paragraph)) &&
				row.cells.every(
					(cell) =>
						cell.paragraphs.every(plainCellParagraph) &&
						(!cell.blocks ||
							cell.blocks.every(
								(nested) => nested.kind === 'paragraph' && plainCellParagraph(nested),
							)),
				),
		)
	);
}

/** A table may move its following anchor one pass later; scope that proof to ordinary tables. */
export function anchorReservationPasses(section: LayoutSection | undefined): number {
	const tables = section?.blocks.filter((block) => block.kind === 'table');
	return tables?.length && tables.every(isPlainWrapTable) ? 4 : 3;
}

interface AnchorReservation {
	section: number;
	paragraph: LayoutParagraph;
	firstPage: number;
}

export function applyAnchorReservation(
	section: LayoutSection,
	paragraph: LayoutParagraph,
): LayoutSection {
	return {
		...section,
		blocks: section.blocks.map((block) => (block.id === paragraph.id ? paragraph : block)),
	};
}

/** Records the direction of page changes for each top-and-bottom picture's anchor. */
export class FloatAnchorMigrations {
	readonly #migrations = new Map<string, { directions: number; firstPage: number }>();

	observe(before: WrapMap, after: WrapMap): void {
		const starts = new Map<string, number>();
		const keyOf = (area: Exclusion) =>
			area.topAndBottom &&
			area.anchorParagraphId !== undefined &&
			area.anchorFloatIndex !== undefined
				? JSON.stringify([area.anchorParagraphId, area.anchorFloatIndex])
				: undefined;
		for (const [index, entries] of before)
			for (const entry of entries) {
				const key = keyOf(entry);
				if (key !== undefined) starts.set(key, index);
			}
		for (const [index, entries] of after)
			for (const entry of entries) {
				const id = entry.anchorParagraphId;
				const key = keyOf(entry);
				if (id === undefined || key === undefined) continue;
				const start = starts.get(key);
				if (start !== undefined && start !== index) {
					const prior = this.#migrations.get(id);
					this.#migrations.set(id, {
						directions: (prior?.directions ?? 0) | (start < index ? 1 : 2),
						firstPage: Math.min(prior?.firstPage ?? Infinity, start, index),
					});
				}
			}
	}

	/** Only one ordinary unbroken anchor may be promoted in an exhausted wrap cycle. */
	plan(sections: readonly LayoutSection[]): AnchorReservation | undefined {
		let target: AnchorReservation | undefined;
		for (const [index, section] of sections.entries()) {
			if ((section.columns?.count ?? 1) !== 1) continue;
			for (const block of section.blocks.slice(1)) {
				const migration = this.#migrations.get(block.id);
				if (
					block.kind !== 'paragraph' ||
					migration?.directions !== 3 ||
					block.pageBreakBefore ||
					block.textFrame ||
					block.keepNext ||
					block.keepLines ||
					!block.floats?.length
				)
					continue;
				if (
					!block.floats.some(ordinaryPicture) ||
					!block.floats.some(ordinaryPicture) ||
					block.floats.some(
						(drawing) =>
							drawing.wrap !== 'topAndBottom' ||
							drawing.relativeFromV !== 'margin' ||
							(!ordinaryPicture(drawing) && !fixedCaption(drawing)),
					)
				)
					continue;
				if (target) return undefined;
				target = {
					section: index,
					paragraph: { ...block, pageBreakBefore: true },
					firstPage: migration.firstPage,
				};
			}
		}
		return target;
	}
}

/** A retry's own wraps must be the same anchored physical rectangles it used to lay out text. */
export function fixedPictureReservation(before: WrapMap, after: WrapMap): boolean {
	if (!sameExclusions(before, after)) return false;
	for (const [index, entries] of before) {
		const other = after.get(index);
		if (
			entries.some((area, i) => {
				const rect = other?.[i];
				return (
					!rect ||
					area.anchorFloatIndex !== rect.anchorFloatIndex ||
					area.spaceAfterAbove !== rect.spaceAfterAbove ||
					JSON.stringify(area.contour) !== JSON.stringify(rect.contour) ||
					Math.abs(area.xPx - rect.xPx) > 1e-6 ||
					Math.abs(area.yPx - rect.yPx) > 1e-6 ||
					Math.abs(area.widthPx - rect.widthPx) > 1e-6 ||
					Math.abs(area.heightPx - rect.heightPx) > 1e-6
				);
			})
		)
			return false;
	}
	return true;
}

export function boundedAnchorPages(
	base: readonly LayoutPageBox[],
	retry: readonly LayoutPageBox[],
	firstPage: number,
	maxAdditionalPages = 1,
): boolean {
	const vacant = (pages: readonly LayoutPageBox[]) =>
		pages.filter((page) => !page.floats?.length && page.columns.every((c) => !c.blocks.length))
			.length;
	if (retry.length > base.length + maxAdditionalPages || vacant(retry) > vacant(base)) return false;
	// The retry may not change any page before the first observed anchor migration. Compare
	// each page on its own so a long, unaffected prefix never needs one large serialization.
	for (const [i, page] of base.entries()) {
		if (page.index >= firstPage) break;
		const candidate = retry[i];
		if (candidate !== page && JSON.stringify(candidate) !== JSON.stringify(page)) return false;
	}
	return true;
}
